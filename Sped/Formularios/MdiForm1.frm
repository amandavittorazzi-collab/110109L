VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Sped"
   ClientHeight    =   6735
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   12345
   Icon            =   "MdiForm1.frx":0000
   LinkTopic       =   "MDIForm1"
   LockControls    =   -1  'True
   ScrollBars      =   0   'False
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   12285
      TabIndex        =   4
      Top             =   0
      Width           =   12345
      Begin VB.Frame FraAnalise 
         Height          =   700
         Left            =   -20
         TabIndex        =   13
         Top             =   -1000
         Visible         =   0   'False
         Width           =   11900
         Begin VB.Label LblAnalise 
            Caption         =   "LblAnalise"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   60
            TabIndex        =   14
            Top             =   150
            Width           =   11595
         End
      End
      Begin Threed.SSCommand CmdLivSintegra 
         Height          =   525
         Left            =   1800
         TabIndex        =   12
         ToolTipText     =   "Seleciona Geração do SINTEGRA"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":08CA
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   525
         Left            =   11280
         TabIndex        =   2
         ToolTipText     =   "Abandonar o Sistema"
         Top             =   0
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":11A4
      End
      Begin Threed.SSCommand CmdWorkEmp 
         Height          =   525
         Left            =   7740
         TabIndex        =   0
         ToolTipText     =   "Data e Empresa de Serviço"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":14BE
      End
      Begin Threed.SSCommand CmdMenu 
         Height          =   525
         Left            =   6480
         TabIndex        =   1
         ToolTipText     =   "Sistema Integrado-Menu"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":17D8
      End
      Begin Threed.SSCommand CmdLivRelApuracao 
         Height          =   525
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Registro de Apuracao"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":20B2
      End
      Begin Threed.SSCommand CmdLivPisCofins 
         Height          =   525
         Left            =   450
         TabIndex        =   8
         ToolTipText     =   "Seleciona Cadastro de Crédito e Débito de Pis e Cofins"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":23CC
      End
      Begin Threed.SSCommand CmdLivSped 
         Height          =   525
         Left            =   900
         TabIndex        =   9
         ToolTipText     =   "Sped Fiscal"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":2CA6
      End
      Begin Threed.SSCommand CmdLivOperRxSuperus 
         Height          =   525
         Left            =   2730
         TabIndex        =   10
         ToolTipText     =   "Integração Superus"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":3580
      End
      Begin Threed.SSCommand CmdLivSpedPisCofins 
         Height          =   525
         Left            =   1350
         TabIndex        =   11
         ToolTipText     =   "Sped Pis Cofins"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":3E5A
      End
      Begin Threed.SSCommand CmdLivAjOnLine 
         Height          =   525
         Left            =   2250
         TabIndex        =   15
         ToolTipText     =   "Ajuste On Line"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":4734
      End
      Begin VB.Label LblLinner 
         Alignment       =   2  'Center
         Caption         =   "07/03/2022 16:49:34"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   285
         Left            =   9000
         TabIndex        =   16
         Top             =   150
         Width           =   615
      End
      Begin VB.Label LblFpgPeriodo 
         AutoSize        =   -1  'True
         Caption         =   "LblFpgPeriodo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   9960
         TabIndex        =   7
         Top             =   420
         Visible         =   0   'False
         Width           =   1020
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         Caption         =   "01/01/01"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   9840
         TabIndex        =   5
         Top             =   90
         Width           =   1335
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8430
         Picture         =   "MdiForm1.frx":500E
         Top             =   0
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image Image2 
         Height          =   480
         Left            =   0
         Picture         =   "MdiForm1.frx":5318
         Top             =   0
         Visible         =   0   'False
         Width           =   480
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   6360
      Width           =   12345
      _ExtentX        =   21775
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   7445
            MinWidth        =   6175
            Picture         =   "MdiForm1.frx":5622
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   794
            MinWidth        =   794
            Object.ToolTipText     =   "Formulário Aberto"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5644
            MinWidth        =   5644
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   4410
            MinWidth        =   4410
            Text            =   "Linner Informática Ltda."
            TextSave        =   "Linner Informática Ltda."
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "04/01/2024"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "11:31"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Crystal.CrystalReport Imprimir 
      Left            =   0
      Top             =   600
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
   Begin VB.Menu MnuCad 
      Caption         =   "&Cadastros"
      Begin VB.Menu MnuCCusto 
         Caption         =   "C&entro de Custo"
         Begin VB.Menu MnuCadCCusto 
            Caption         =   "C&adastro"
         End
         Begin VB.Menu MnuCCustoGrupo 
            Caption         =   "&Grupo"
         End
      End
      Begin VB.Menu MnuCidCep 
         Caption         =   "C&idade/CEPs"
         Begin VB.Menu MnuCadMunicipio 
            Caption         =   "&Município"
         End
         Begin VB.Menu MnuCepPadrao 
            Caption         =   "&Nacionais"
         End
         Begin VB.Menu MnuCep 
            Caption         =   "&Registrados e Internacionais"
         End
      End
      Begin VB.Menu MnuLivCFOP 
         Caption         =   "&CFOP-Codigos Físcais"
      End
      Begin VB.Menu MnuLivECF 
         Caption         =   "&ECF-Emissor de Cupom Fiscal"
      End
      Begin VB.Menu MnuCadastroEmpresa 
         Caption         =   "&Empresa"
         Begin VB.Menu MnuCadEmpresa 
            Caption         =   "Ca&dastro Básico"
         End
         Begin VB.Menu MnuLivCadEmpresa 
            Caption         =   "&Dados Fiscais"
         End
         Begin VB.Menu MnuVincEmpresa 
            Caption         =   "&Vinculo Empresa"
         End
      End
      Begin VB.Menu MnuCadastroContabilista 
         Caption         =   "&Dados do Contabilista"
      End
      Begin VB.Menu MnuLivEstInv 
         Caption         =   "&Movimentações do Inventário Fiscal"
      End
      Begin VB.Menu MnuLivEstMov 
         Caption         =   "&Movimentações do Estoques Fiscais"
      End
      Begin VB.Menu MnuLivParametro 
         Caption         =   "&Parametros"
      End
      Begin VB.Menu MnuLivSTributaria 
         Caption         =   "&Situação Tributária (CST)"
      End
      Begin VB.Menu MnuCobDocTipo 
         Caption         =   "Ti&pos de Documento"
      End
      Begin VB.Menu MnuCadastroTipoMovimento 
         Caption         =   "&Tipos de Movimentos"
         Begin VB.Menu MnuCadTipoMovimento 
            Caption         =   "&Cadastro"
         End
         Begin VB.Menu MnuCadTipoMovimentoGr 
            Caption         =   "&Grupo"
         End
      End
   End
   Begin VB.Menu MnuLivEfdIcms 
      Caption         =   "&EFD Icms"
      Begin VB.Menu MnuLivApur 
         Caption         =   "&Tabelas de Apuração"
         Begin VB.Menu MnuLivCodApuracao 
            Caption         =   "&Códigos de Apurações Físcais/Sped"
         End
         Begin VB.Menu MnuLivApuracao 
            Caption         =   "&Manutenção e Geração da Apuração de Icms"
         End
      End
      Begin VB.Menu MnuAuditorSpedFiscal 
         Caption         =   "&Auditor das Movimentações"
      End
      Begin VB.Menu MnuLivRelApuracao 
         Caption         =   "&Registro de Apuração"
      End
      Begin VB.Menu MnuLivSped 
         Caption         =   "&Gerar Arquivo"
      End
   End
   Begin VB.Menu MnuEfdContribuicoes 
      Caption         =   "&EFD Contribuições"
      Begin VB.Menu MnuLivSpedPisCofinsI 
         Caption         =   "&Tabelas de Apuração"
         Begin VB.Menu MnuLivSpedPisCofinsApurPis 
            Caption         =   "Apuração de Ajustes do Pis/Cofins"
         End
         Begin VB.Menu MnuLivSpedPisCofinsApur 
            Caption         =   "&Apuração de Bases"
         End
         Begin VB.Menu MnuLivSpedPisCofinsBaseCalc 
            Caption         =   "&Código da Base de Calculo do Crédito"
         End
         Begin VB.Menu MnuLivSpedPisCofinsTipcred 
            Caption         =   "&Código de Tipo do Crédito"
         End
         Begin VB.Menu MnuLivSpedPisCofinsClasCred 
            Caption         =   "&Vínculos de Classe de Credito"
         End
      End
      Begin VB.Menu MnuLivSpedPisCofinsMov 
         Caption         =   "&Outros Lançamentos"
         Begin VB.Menu MnuLivPisCofinsCtaContM 
            Caption         =   "&Cadastro de Contas Contábeis Bloco M"
         End
         Begin VB.Menu MNUL 
            Caption         =   "-"
         End
         Begin VB.Menu MnuLivPisCofins 
            Caption         =   "&Conferência de Débito e Crédito"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovDupF 
            Caption         =   "&Duplicação do Bloco F"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMov0111 
            Caption         =   "&Registro 0111-Receita Bruta Mensal"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovF100 
            Caption         =   "&Registro F100-Atribuições e Créditos"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovF120 
            Caption         =   "&Registro F120-Encargos de Depreciação"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovF130 
            Caption         =   "&Registro F130-Aquisição/Contribuição"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovF150 
            Caption         =   "&Registro F150-Estoque de Abertura"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovF550 
            Caption         =   "&Registro F550-Consolidação das Operações com Base no Lucro Presumido"
            Visible         =   0   'False
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovF600 
            Caption         =   "&Registro F600-Contribuição Retida na Fonte"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovF700 
            Caption         =   "&Registro F700-Deduções Diversas"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovF800 
            Caption         =   "&Registro F800-Incorporação,Fusão e Cisão"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMov1100 
            Caption         =   "&Registro 1100/1500-Controle de Crédito Fiscais"
         End
      End
      Begin VB.Menu MnuAuditorSpedPisCofins 
         Caption         =   "&Auditor das Movimentações"
      End
      Begin VB.Menu MnuLivSpedPisCofins 
         Caption         =   "&Gerar Arquivo"
      End
   End
   Begin VB.Menu MnuRelatorio 
      Caption         =   "&Relatórios"
      Begin VB.Menu MnuLivRelFecp 
         Caption         =   "&FECP"
      End
      Begin VB.Menu MnuPisCofins 
         Caption         =   "&Pis e Cofins"
         Begin VB.Menu MnuLivRelPisCofins 
            Caption         =   "&Diversos"
         End
         Begin VB.Menu MnuLivRelPisCofinsCfop 
            Caption         =   "&Diversos - Cfop"
         End
         Begin VB.Menu MnuLivRelPisCofinsEntrada 
            Caption         =   "&Entradas/Saídas (Memória de Calculo)"
         End
         Begin VB.Menu MnuLivRelPisCofinsIsento 
            Caption         =   "&Relatório de Valores de Entradas e Saidas de Produtos"
         End
      End
   End
   Begin VB.Menu MnuOperacional 
      Caption         =   "&Operacionais"
      Begin VB.Menu MnuLivAjOnLine 
         Caption         =   "&Ajuste On Line"
      End
      Begin VB.Menu MnuLivAjOnLineLin 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivOpeArq 
         Caption         =   "&Arquivos Magnéticos"
         Begin VB.Menu Sintegra 
            Caption         =   "&Sintegra"
         End
      End
      Begin VB.Menu MnuLivOperTxRx 
         Caption         =   "&Importação"
         Begin VB.Menu MnuLivOperTxRxCad 
            Caption         =   "&Dados Importados"
            Begin VB.Menu MnuEstGems 
               Caption         =   "&GEMS-Gerador Entradas/Movimentações/Saídas"
            End
            Begin VB.Menu MnuVendaPedido 
               Caption         =   "&Pedidos de Vendas"
            End
            Begin VB.Menu MnuVendaEcf 
               Caption         =   "&Vendas de ECFs"
            End
         End
         Begin VB.Menu LinhaIntegracao1 
            Caption         =   "-"
         End
         Begin VB.Menu MnuLivOperRxSuperus 
            Caption         =   "&Superus"
         End
      End
      Begin VB.Menu Linha001 
         Caption         =   "-"
      End
      Begin VB.Menu MnuCadClienteCnpjIe 
         Caption         =   "&Verificar Cnpj e IE de Clientes/Destinatário"
      End
      Begin VB.Menu MnuCadFornecedorCnpjIe 
         Caption         =   "&Verificar Cnpj e IE de Fornecedores"
      End
   End
   Begin VB.Menu MnuMenu 
      Caption         =   "&Menu"
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Ativar As String
Private Sub MDIForm_Load()

    '*****************************************************************************************************************************
    VersionPro = "10.02.12"
    '*****************************************************************************************************************************
    AtivarMdi
    '*****************************************************************************************************************************
    Picture1.Visible = False
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Show: DoEvents
    '*****************************************************************************************************************************
    If Val(Right(ServicoLoja, 2)) = 0 Then
        ServicoLoja = ServicoLoja + TblWorkEmp("Empresa")
    End If
    '*****************************************************************************************************************************
    AbrirLiberacao
    Ativar = "Sair"
    Sair = False
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    SQL = "SELECT CEP FROM   CadEmpresa WHERE  Codigo=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CEP = TblCons("CEP")
    SQL = "SELECT UF FROM   CEP WHERE  Codigo=" + MSqlStr(CEP) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Ms = "O Cep(" + CEP + ")informado no cadastro de empresa não existe cadastrado." + Chr(13) + Chr(13)
        Ms = Ms + "Necessário importar os dados cadastrais." + Chr(13)
        MsgBox Ms, vbExclamation, ""
        FrmLivOperRxSuperus.Show
        Picture1.Visible = True
        Exit Sub
    End If
    UF = TblCons("UF")
    '*****************************************************************************************************************************
    SQL = " SELECT Codigo FROM   CadEmpresa WHERE  Codigo='00'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = "INSERT INTO CadEmpresa(Codigo,Nome,Cep)SELECT '00','Nao Cadastrado','00000000' FROM DUAL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Ns = ""
    SQL = "SELECT LC.Codigo,E.Fantasia FROM   LivCadEmpresa LC,CadEmpresa E" + Chr(13)
    SQL = SQL + "WHERE  LC.Codigo=E.Codigo" + Chr(13)
    SQL = SQL + "  AND    LC.RegApur IS NULL" + Chr(13)
    SQL = SQL + "  AND    LC.Codigo=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "ORDER BY 1,2" + Chr(13)
    Set TblEmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblEmp.EOF) Then
        Ns = TblEmp("Codigo") + "-" + TblEmp("Fantasia")
        MsgBox "Necessário informar o Regime Tributário da empresa:" + Chr(13) + Ns, vbExclamation, ""
        FrmLivCadEmpresa.Show
        Picture1.Visible = True
        Exit Sub
    End If
    Set TblEmp = Nothing
    '*****************************************************************************************************************************
    Picture1.Visible = True
    '*****************************************************************************************************************************
    CmdWorkEmp.SetFocus
End Sub
'********************************************************************************************************************************
Private Sub MDIForm_Resize()
    CmdSair.Left = MDIForm1.Width - 700
End Sub
Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
     If Ativar = "Sair" Then
        MsgSair = MsgBox("Deseja realmente abandonar a aplicação ?", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
        If MsgSair = vbYes Then
            Cancel = False
        Else
            Cancel = True
        End If
    End If
End Sub
'*************************************************************************************
'***************************   CHAMADAS DE PROGRAMAS  ********************************
'***********************************  PADRAO  ****************************************
'*************************************************************************************

Private Sub CmdWorkEmp_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Data e Empresa de Serviço"
    StatusBar1.Panels(1).Picture = CmdWorkEmp.Picture
End Sub
Private Sub CmdWorkEmp_Click()
    FrmMnuWorkEmp.Show
End Sub
Private Sub DAPI_Click()
    FrmLivDapi.Show
End Sub
Private Sub MnuLivGia_Click()
    FrmLivGia.Show
End Sub
Private Sub MnuLivGiaRj_Click()
    FrmLivGiaRJ.Show
End Sub
Private Sub MnuAuditorSpedFiscal_Click()
    FrmLivAuditorSpedFiscal.Show
End Sub
Private Sub MnuAuditorSpedPisCofins_Click()
    FrmLivAuditorSpedPisCofins.Show
End Sub
Private Sub MnuCep_Click()
    FrmCep.Show
End Sub
Private Sub MnuCepPadrao_Click()
    FrmCepPadrao.Show
End Sub
Private Sub MnuLivRelDipam_Click()
    Ms = "ICMS/SP - Informações para a DIPAM dentro da Nova Gia" + Chr(13)
    Ms = Ms + "Regulamentação - Portaria CAT nº 45 de 11/06/2001" + Chr(13) + Chr(13)
    Ms = Ms + "A partir de janeiro de 2001 todos os dados necessários para apuração" + Chr(13)
    Ms = Ms + "apuração do Índice de Participação dos Munícipios na Arrecadação," + Chr(13)
    Ms = Ms + "que antes era realizado através da DIPAM, foram incorporados à Nova Gia." + Chr(13)
    Ms = Ms + "Desta forma, a DIPAM para o ano base 2001será extinta." + Chr(13)
    Ms = Ms + "Entretanto, os contribuintes deveriam estar atentos para o campo DIPAM" + Chr(13)
    Ms = Ms + "dentro do programa gerador da Nova Gia, e o seu correto preenchimento." + Chr(13)
    MsgBox Ms, vbExclamation, "Atenção, Não mais Obrigatório ..."
End Sub
Private Sub MnuLivSpedPisCofins_Click()
    On Error Resume Next
    FrmLivSpedPisCofins.Show
End Sub
Private Sub CmdLivSpedPisCofins_Click()
   On Error Resume Next
   FrmLivSpedPisCofins.Show
End Sub
Private Sub CmdLivSpedPisCofins_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do Sped PisCofins"
   StatusBar1.Panels(1).Picture = CmdLivSpedPisCofins.Picture
End Sub
Private Sub MnuLivSpedPisCofinsApur_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsApur.Show
End Sub
Private Sub MnuLivSpedPisCofinsApurPis_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsApurPis.Show
End Sub
Private Sub MnuLivSpedPisCofinsBaseCalc_Click()
    On Error Resume Next
    FrmLivsPedPisCofinsBaseCalc.Show
End Sub
Private Sub MnuLivSpedPisCofinsTipcred_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsTipCred.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovDupF_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsMovDupF.Show
End Sub
Private Sub MnuLivSpedPisCofinsMov0111_Click()
    On Error Resume Next
    FrmLivSpedPisCofins0111.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF100_Click()
    On Error Resume Next
    FrmLivsPedPisCofinsF100.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF120_Click()
    On Error Resume Next
    FrmLivsPedPisCofinsF120.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF130_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF130.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF150_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF150.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF550_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF550.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF600_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF600.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF700_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF700.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF800_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF800.Show
End Sub
Private Sub MnuLivSpedPisCofinsMov1100_Click()
    On Error Resume Next
    FrmLivSpedPisCofins1100.Show
End Sub
Private Sub MnuLivSpedPisCofinsClasCred_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsClasCred.Show
End Sub

'*************************************************************************************
Private Sub MnuLivSTributaria_Click()
    FrmLivSTributaria.Show
End Sub
Private Sub CmdSair_Click()
    Ativar = "Sair"
    Unload Me
End Sub
Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Abandonar o Sistema"
    StatusBar1.Panels(1).Picture = CmdSair.Picture
End Sub
'*************************************************************************************
Private Sub MnuMenu_Click()
    CmdMenu_Click
End Sub
Private Sub CmdMenu_Click()
    Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\Menu.Exe"
    If Not ArquivExiste(Ativar) Then
       Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\StorePro.Exe"
    End If
    If Not ArquivExiste(Ativar) Then
       Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\Store.Exe"
    End If
    Unload Me
End Sub
Private Sub CmdMenu_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Sistema Integrado - Menu"
   StatusBar1.Panels(1).Picture = CmdMenu.Picture
End Sub
'*************************************************************************************
'***************************   CHAMADAS DE PROGRAMAS  ************************************
'*************************************************************************************
'*************************************************************************************
Private Sub MnuCadEmpresa_Click()
    FrmCadEmpresa.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCadEmpresa_Click()
    FrmLivCadEmpresa.Show
End Sub
'*************************************************************************************
Private Sub MnuVincEmpresa_Click()
    FrmVinculoEmpresa.Show
End Sub
'*************************************************************************************
Private Sub MnuCadastroContabilista_Click()
    FrmCadContabilista.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCodApuracao_Click()
    FrmLivCodApuracao.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCFOP_Click()
    FrmLivCFOP.Show
End Sub
'******************************************************************************************
Private Sub MnuLivECF_Click()
    FrmLivEcf.Show
End Sub
'*************************************************************************************
Private Sub MnuLivApuracao_Click()
    FrmLivResumoApuracao.Show
End Sub
'*************************************************************************************
Private Sub MnuCadCCusto_Click()
    FrmCadCCusto.Show
End Sub
'*************************************************************************************
Private Sub MnuCCustoGrupo_Click()
    FrmCadCCustoGrupo.Show
End Sub
'*************************************************************************************
Private Sub CmdLivCiapCaf_Click()
   FrmLivCiapCaf.Show
End Sub
Private Sub CmdLivCiapCaf_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Cadastro do CIAP Bens e Calculos"
   StatusBar1.Panels(1).Picture = CmdLivCiapCaf.Picture
End Sub
Private Sub MnuLivCiapCaf_Click()
    FrmLivCiapCaf.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCiapFator_Click()
    FrmLivCiapFator.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCiapMov_Click()
    FrmLivCiapMov.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCiapTipo_Click()
    FrmLivCiapTipo.Show
End Sub
'*************************************************************************************
Private Sub MnuCadDestinatario_Click()
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
       FrmCadDestinatario.Show
    Else
       FrmCadCliente.Show
    End If
End Sub
'*************************************************************************************
Private Sub MnuLivDepartamento_Click()
    FrmLivDepartamento.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDepartamentoServ_Click()
    FrmLivDepartamentoServ.Show
End Sub
'*************************************************************************************
Private Sub MnuCadFornecedor_Click()
    FrmCadFornecedor.Show
End Sub
'*************************************************************************************
Private Sub MnuCadMunicipio_Click()
    FrmCadMunicipio.Show
End Sub
'*************************************************************************************
Private Sub MnuCobDocTipo_Click()
    FrmCobDocTipo.Show
End Sub
Private Sub MnuCadTipoMovimento_Click()
    FrmCadTipoMovimento.Show
End Sub
'*************************************************************************************
Private Sub MnuCadTipoMovimentoGr_Click()
    FrmCadTipoMovimentoGr.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstCons_Click()
     FrmLivEstConsulta.Show
End Sub
'*************************************************************************************
Private Sub MnuLivConsFornecedor_Click()
    FrmLivConsFornecedor.Show
End Sub
'*************************************************************************************
Private Sub MnuLivConsProduto_Click()
    FrmLivConsProduto.Show
End Sub
'*************************************************************************************
Private Sub MnuLivValidadorFiscal_Click()
    FrmLivValidadorFiscal.Show
End Sub
'*************************************************************************************
Private Sub MnuLivParametro_Click()
    FrmLivParametro.Show
End Sub
'*************************************************************************************
Private Sub MnuLivPisCofinsCtaContM_Click()
    FrmLivPisCofinsCtaContM.Show
End Sub
'*************************************************************************************
Private Sub MnuLivPisCofins_Click()
   FrmLivPisCofins.Show
End Sub
Private Sub CmdLivPisCofins_Click()
   FrmLivPisCofins.Show
End Sub
Private Sub CmdLivPisCofins_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Cadastro de Crédito e Débito de Pis e Cofins"
   StatusBar1.Panels(1).Picture = CmdLivPisCofins.Picture
End Sub
'*************************************************************************************
Private Sub CmdLivRelApuracao_Click()
   FrmLivRelApuracao.Show
End Sub
Private Sub CmdLivRelApuracao_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Registro de Apuracao"
   StatusBar1.Panels(1).Picture = CmdLivRelApuracao.Picture
End Sub
Private Sub MnuLivRelApuracao_Click()
   FrmLivRelApuracao.Show
End Sub
'*************************************************************************************
Private Sub CmdLivRelEntrada_Click()
   FrmLivRelEntrada.Show
End Sub
Private Sub CmdLivRelEntrada_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Registro de Entrada"
   StatusBar1.Panels(1).Picture = CmdLivRelEntrada.Picture
End Sub
Private Sub MnuLivRelEntrada_Click()
   FrmLivRelEntrada.Show
End Sub
'*************************************************************************************
Private Sub CmdLivRelSaida_Click()
   FrmLivRelSaida.Show
End Sub
Private Sub CmdLivRelSaida_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Registro de Saídas"
   StatusBar1.Panels(1).Picture = CmdLivRelSaida.Picture
End Sub
Private Sub MnuLivRelSaida_Click()
    FrmLivRelSaida.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelSpedPisCofinsCst_Click()
    FrmLivRelSpedPisCofinsCst.Show
End Sub
'*************************************************************************************
'***************************   ESTOQUES   ********************************************
'*************************************************************************************
Private Sub MnuLivProdutoAgrupar_Click()
    FrmLivProdutoAgrupar.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstConsulta_Click()
    FrmLivEstConsulta.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstMod3_Click()
    FrmLivEstMod3.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstMod7_Click()
    FrmLivEstMod7.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstMod7BaseFisico_Click()
    FrmLivEstMod7BaseFisico.Show
End Sub
'*************************************************************************************
Private Sub MnuEstGemsVendaEcfTx_Click()
    On Error Resume Next
    FrmLivVendaEcfGemsTxSd.Show
End Sub
'*************************************************************************************
Private Sub MnuEstGemsVendaPedTx_Click()
    FrmLivVendaPedGemsTxSd.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstMov_Click()
    FrmLivEstMovimento.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstAgrupar_Click()
    On Error Resume Next
    FrmLivEstAgrupar.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstEfetivar_Click()
    On Error Resume Next
    FrmLivEstEfetivar.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstGemsEfetEstoque_Click()
    On Error Resume Next
    FrmLivEstGemsEfetEstoque.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstInv_Click()
    FrmLivEstInv.Show
End Sub
'*************************************************************************************
Private Sub MnuCadProdutoPlanilha_Click()
    FrmCadProdutoPlanilha.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstVerifica_Click()
    FrmLivEstVerifica.Show
End Sub
'*************************************************************************************
'************************** RELATORIOS ***********************************************
'*************************************************************************************
Private Sub CmdLivBloqueio_Click()
   FrmLivBloqueio.Show
End Sub
Private Sub CmdLivBloqueio_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Bloquear Manutenção de Registros"
   StatusBar1.Panels(1).Picture = CmdLivBloqueio.Picture
End Sub
Private Sub MnuLivBloqueio_Click()
   FrmLivBloqueio.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDiferenca_Click()
   FrmLivDiferenca.Show
End Sub
'*************************************************************************************
Private Sub MnuLivTxTerceiros_Click()
    FrmLivTxTerceiros.Show
End Sub
'*************************************************************************************
Private Sub MnuLivTxGemsDos_Click()
   FrmLivTxGemsDos.Show
End Sub
'*************************************************************************************
Private Sub MnuLivTxPedidoDos_Click()
   FrmLivTxPedidoDos.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCabec_Click()
    FrmLivRelCabec.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCartaCorrecao_Click()
   FrmLivRelCartaCorrecao.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelTermo_Click()
    FrmLivTermo.Show
End Sub
'*************************************************************************************
Private Sub MnuCadClienteCnpjIe_Click()
    FrmCadClienteCnpjIe.Show
End Sub
'*************************************************************************************
Private Sub MnuCadFornecedorCnpjIe_Click()
    FrmCadFornecedorCnpjIe.Show
End Sub
'*************************************************************************************
Private Sub MnuCodPessoas_Click()
    FrmCodPessoas.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelECFMapa_Click()
    FrmLivRelEcfMapa.Show
End Sub
'*************************************************************************************
Private Sub MnuRelLivEstMovimento_Click()
    FrmRelLivEstMovimento.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelDivEcf_Click()
    FrmLivRelDiversosEcf.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelDivEntrada_Click()
   FrmLivRelDiversosEntrada.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelDivSaida_Click()
   FrmLivRelDiversosSaida.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelFecp_Click()
    FrmLivRelFecp.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofins_Click()
   FrmLivRelPisCofins.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofinsCfop_Click()
    FrmLivRelPisCofinsCfop.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofinsEntrada_Click()
    FrmLivRelPisCofinsEntrada.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofinsIsento_Click()
    FrmLivRelPisCofinsIsento.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofinsTMClick()
   FrmLivRelPisCofinsTM.Show
End Sub
'*************************************************************************************
Private Sub CmdLivGIA_Click()
   FrmLivGia.Show
End Sub
Private Sub CmdLivGIA_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração da GIA"
   StatusBar1.Panels(1).Picture = CmdLivGia.Picture
End Sub
'*************************************************************************************
Private Sub CmdLivNfPta_Click()
   FrmLivNfPta.Show
End Sub
Private Sub CmdLivNfPta_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração da Nota Fiscal Paulista"
   StatusBar1.Panels(1).Picture = CmdLivNFPta.Picture
End Sub
Private Sub MnuLivNfPta_Click()
   FrmLivNfPta.Show
End Sub
'*************************************************************************************
Private Sub MnuLivSintegra_Click()
   On Error Resume Next
   FrmLivSintegra.Show
End Sub
Private Sub CmdLivSintegra_Click()
   On Error Resume Next
   FrmLivSintegra.Show
End Sub
Private Sub CmdLivSintegra_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do SINTEGRA"
   StatusBar1.Panels(1).Picture = CmdLivSintegra.Picture
End Sub
'*************************************************************************************
Private Sub Sintegra_Click()
    On Error Resume Next
    FrmLivSintegra.Show
End Sub
'*************************************************************************************
Private Sub MnuLivSped_Click()
   On Error Resume Next
   FrmLivSped.Show
End Sub
Private Sub CmdLivSped_Click()
   On Error Resume Next
   FrmLivSped.Show
End Sub
Private Sub CmdLivSped_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do Sped Fiscal"
   StatusBar1.Panels(1).Picture = CmdLivSped.Picture
End Sub
'*************************************************************************************
Private Sub MnuLivOpeArqCat44_Click()
   On Error Resume Next
   FrmLivOpeArqCat44.Show
End Sub
'*************************************************************************************
Private Sub MnuLivOpeRelCat44_Click()
   On Error Resume Next
   FrmLivOpeRelCat44.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDsn_Click()
   On Error Resume Next
   FrmLivDsn.Show
End Sub
Private Sub CmdLivDsn_Click()
   On Error Resume Next
   FrmLivDsn.Show
End Sub
Private Sub CmdLivDsn_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Declaração do Simples Nacional-Portaria CAT 16/02/2009"
   StatusBar1.Panels(1).Picture = CmdLivSintegra.Picture
End Sub
'*************************************************************************************
'*********************** INTEGRAÇÃO TERCEIROS ****************************************
'*************************************************************************************
Private Sub MnuVendaEcf_Click()
    FrmVendaEcf.Show
End Sub
'*************************************************************************************
Private Sub MnuEstGems_Click()
    Flag51 = False
    FrmEstGems.Show
End Sub
'*************************************************************************************
Private Sub MnuVendaPedido_Click()
    FrmVendaPedido.Show
End Sub
'*************************************************************************************
Private Sub MnuLivOperRxSimusAuditoria_Click()
    FrmLivOperRxSimusAuditoria.Show
End Sub
'*************************************************************************************
Private Sub MnuLivOperRxSimus_Click()
    On Error Resume Next
    FrmLivOperRxSimus.Show
End Sub
'*************************************************************************************
Private Sub MnuLivOperRxSuperus_Click()
    On Error Resume Next
    FrmLivOperRxSuperus.Show
End Sub
Private Sub CmdLivOperRxSuperus_Click()
    On Error Resume Next
    FrmLivOperRxSuperus.Show
End Sub
Private Sub CmdLivOperRxSuperus_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Integração Superus"
    StatusBar1.Panels(1).Picture = CmdLivOperRxSuperus.Picture
End Sub
'*************************************************************************************
Private Sub MnuLivAjOnLine_Click()
    '*************************************************************************************
    On Error Resume Next
    '*************************************************************************************
    Transfer = "AJUSTAR"
    '*************************************************************************************
    FrmLivAjusteViewFiscais.Show
    '*************************************************************************************
End Sub
Private Sub CmdLivAjOnLine_Click()
    '*************************************************************************************
    On Error Resume Next
    '*************************************************************************************
    Transfer = "AJUSTAR"
    '*************************************************************************************
    FrmLivAjusteViewFiscais.Show
    '*************************************************************************************
End Sub
Private Sub CmdLivAjOnLine_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Ajuste On Line"
   StatusBar1.Panels(1).Picture = CmdLivAjOnLine.Picture
End Sub
Private Sub MDIForm_Unload(Cancel As Integer)
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = " SELECT TABLEName " + Chr(13)
        SQL = SQL + " FROM   Pg_CataLog.Pg_TABLES" + Chr(13)
        SQL = SQL + " WHERE UPPER (TABLEName) LIKE " + MSqlStr("T" + UsuarioCodigo + "%") + Chr(13)
        SQL = SQL + " AND   TABLEName NOT LIKE '%WORKEMP%'" + Chr(13)
        SQL = SQL + " ORDER BY TABLEName" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '*****************************************************************************************************************
                Me.Caption = "Eliminando Tabela " + TblCons("TABLEName")
                '*****************************************************************************************************************
                SQL = " DROP TABLE " + TblCons("TABLEName")
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    If UsuarioBanco = "ORACLE" Then
        '*************************************************************************************************************************
        SQL = " SELECT USER||'.'||TABLE_NAME AS Tabela" + Chr(13)
        SQL = SQL + " FROM USER_TABLES" + Chr(13)
        SQL = SQL + " WHERE  TABLE_NAME LIKE " + MSqlStr("T" + UsuarioCodigo + "%") + Chr(13)
        SQL = SQL + " AND    TABLE_NAME NOT LIKE '%WORKEMP%'" + Chr(13)
        SQL = SQL + " ORDER BY USER||'.'||TABLE_NAME" + Chr(13)
        Set TblPSqlTab = AbreTabela.SqlSELECT(SQL)
        If Not (TblPSqlTab.EOF) Then
            TblPSqlTab.MoveFirst
            While Not (TblPSqlTab.EOF)
                Tabela = TblPSqlTab("Tabela")
                '*****************************************************************************************************************
                Me.Caption = "Eliminando Tabela " + TblPSqlTab("Tabela")
                '*****************************************************************************************************************
                PSql = "DROP TABLE " + Tabela
                AbreTabela.SqlSELECT (PSql)
                '*****************************************************************************************************************
                TblPSqlTab.MoveNext
            Wend
        End If
        Set TblPSqlTab = Nothing
    End If
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    On Error GoTo 1000
    Arquivo.Close
    Set Arquivo = Nothing
    Set TblCons = Nothing
    Set TblEmpresa = Nothing
    If Ativar = "Sair" Then
        If ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Livro\Livro.Vbp") Then Exit Sub
        If ArquivExiste("C:\LINNER\Libera.Sen") Then Kill "C:\LINNER\Libera.Sen"
        Unload Me
        Exit Sub
    Else
        Open "C:\LINNER\Libera.Sen" For Output As 1
        Print #1, UsuarioOracle
        Print #1, SenhaOracle
        Print #1, ServicoOracle
        Print #1, UsuarioSenha
        Print #1, UsuarioLinner
        Close #1
        Arq = Ativar
        RetVal = Shell(Arq, vbNormalFocus)
        Exit Sub
    End If
1000
    End
End Sub

