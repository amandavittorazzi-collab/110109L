VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Livro"
   ClientHeight    =   6645
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   11895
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
      Height          =   615
      Left            =   0
      Picture         =   "MdiForm1.frx":030A
      ScaleHeight     =   555
      ScaleWidth      =   11835
      TabIndex        =   4
      Top             =   0
      Visible         =   0   'False
      Width           =   11895
      Begin VB.CommandButton CmdTeste 
         Caption         =   "Teste"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   9700
         TabIndex        =   25
         Top             =   270
         Visible         =   0   'False
         Width           =   645
      End
      Begin VB.CheckBox ChkAnalisarQuery 
         Caption         =   "Check1"
         Height          =   225
         Left            =   11070
         TabIndex        =   23
         ToolTipText     =   "Analisar Query"
         Top             =   30
         Visible         =   0   'False
         Width           =   195
      End
      Begin VB.Frame FraAnalise 
         Height          =   700
         Left            =   -20
         TabIndex        =   21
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
            TabIndex        =   22
            Top             =   150
            Width           =   11595
         End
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
         Picture         =   "MdiForm1.frx":0F4C
      End
      Begin Threed.SSCommand CmdWorkEmp 
         Height          =   525
         Left            =   7000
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
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":1266
      End
      Begin Threed.SSCommand CmdMenu 
         Height          =   525
         Left            =   6400
         TabIndex        =   1
         ToolTipText     =   "Sistema Integrado-Menu"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":1580
      End
      Begin Threed.SSCommand CmdLivRelEntrada 
         Height          =   525
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Registro de Entrada"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":1E5A
      End
      Begin Threed.SSCommand CmdLivRelSaida 
         Height          =   525
         Left            =   400
         TabIndex        =   7
         ToolTipText     =   "Registro de Saídas"
         Top             =   0
         Width           =   405
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":2734
      End
      Begin Threed.SSCommand CmdLivGia 
         Height          =   525
         Left            =   800
         TabIndex        =   8
         ToolTipText     =   "Seleciona Geração da GIA"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":300E
      End
      Begin Threed.SSCommand CmdLivRelApuracao 
         Height          =   525
         Left            =   1200
         TabIndex        =   9
         ToolTipText     =   "Registro de Apuracao"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":3328
      End
      Begin Threed.SSCommand CmdLivBloqueio 
         Height          =   525
         Left            =   4000
         TabIndex        =   10
         ToolTipText     =   "Bloquear Manutenção de Registros"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":3642
      End
      Begin Threed.SSCommand CmdLivSintegra 
         Height          =   525
         Left            =   3200
         TabIndex        =   11
         ToolTipText     =   "Seleciona Geração do SINTEGRA"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":3F1C
      End
      Begin Threed.SSCommand CmdLivPisCofins 
         Height          =   525
         Left            =   2400
         TabIndex        =   13
         ToolTipText     =   "Seleciona Cadastro de Crédito e Débito de Pis e Cofins"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":47F6
      End
      Begin Threed.SSCommand CmdLivCiapCaf 
         Height          =   525
         Left            =   2000
         TabIndex        =   14
         ToolTipText     =   "Seleciona Cadastro do CIAP Bens e Calculos"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":50D0
      End
      Begin Threed.SSCommand CmdLivNFPta 
         Height          =   525
         Left            =   2800
         TabIndex        =   15
         ToolTipText     =   "Seleciona Movimentações Estoque Fiscal"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":59AA
      End
      Begin Threed.SSCommand CmdLivDsn 
         Height          =   525
         Left            =   3600
         TabIndex        =   16
         ToolTipText     =   "Declaração do Simples Nacional-Portaria CAT 16/02/2009"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":6284
      End
      Begin Threed.SSCommand CmdLivSped 
         Height          =   525
         Left            =   4400
         TabIndex        =   17
         ToolTipText     =   "Sped Fiscal"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":6B5E
      End
      Begin Threed.SSCommand CmdLivOperRxSuperus 
         Height          =   525
         Left            =   5600
         TabIndex        =   18
         ToolTipText     =   "Integração Superus"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":7438
      End
      Begin Threed.SSCommand CmdLivSpedPisCofins 
         Height          =   525
         Left            =   4800
         TabIndex        =   19
         ToolTipText     =   "Sped Pis Cofins"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":7D12
      End
      Begin Threed.SSCommand CmdLivAjOnLine 
         Height          =   525
         Left            =   6000
         TabIndex        =   20
         ToolTipText     =   "Ajuste On Line"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":85EC
      End
      Begin Threed.SSCommand CmdLivSpedReinf 
         Height          =   525
         Left            =   5200
         TabIndex        =   24
         ToolTipText     =   "EFD-REINF"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":8EC6
      End
      Begin Threed.SSCommand CmdLivRelApuracaoIpi 
         Height          =   525
         Left            =   1600
         TabIndex        =   26
         ToolTipText     =   "Registro de Apuracao de Ipi"
         Top             =   0
         Width           =   400
         _Version        =   65536
         _ExtentX        =   706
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
         Picture         =   "MdiForm1.frx":97A0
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
         TabIndex        =   12
         Top             =   420
         Visible         =   0   'False
         Width           =   1020
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         Caption         =   "01/01/01"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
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
         Top             =   60
         Width           =   1335
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   7995
         Picture         =   "MdiForm1.frx":A07A
         Top             =   0
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image Image2 
         Height          =   480
         Left            =   0
         Picture         =   "MdiForm1.frx":A384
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
      Top             =   6270
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   6651
            MinWidth        =   6175
            Picture         =   "MdiForm1.frx":A68E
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
            TextSave        =   "02/09/2025"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "16:22"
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
      Begin VB.Menu MnuCadCenCusto 
         Caption         =   "C&entro de Custo"
         Begin VB.Menu MnuCadCentro 
            Caption         =   "&Cadastro"
         End
         Begin VB.Menu MnuCadGrupo 
            Caption         =   "&Grupo"
         End
      End
      Begin VB.Menu MnuCidadeCep 
         Caption         =   "Ci&dades/CEPs"
         Begin VB.Menu MnuCadMunicipios 
            Caption         =   "&Municípios"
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
      Begin VB.Menu MnuCadastroEmpresa 
         Caption         =   "&Empresa"
         Begin VB.Menu MnuCadEmpresa 
            Caption         =   "Ca&dastro Básico"
         End
         Begin VB.Menu MnuLivCadEmpresa 
            Caption         =   "&Dados Fiscais"
         End
         Begin VB.Menu MnuVincEmpresa 
            Caption         =   "&Vinculo Empresa-Superus"
         End
      End
      Begin VB.Menu MnuCadastroContabilista 
         Caption         =   "&Dados do Contabilista"
      End
      Begin VB.Menu MnuCadDestinatario 
         Caption         =   "&Destinatários"
      End
      Begin VB.Menu MnuLivDepartamento 
         Caption         =   "&Departamentos Fiscais"
      End
      Begin VB.Menu MnuCadFornecedor 
         Caption         =   "&Fornecedores"
      End
      Begin VB.Menu MnuLivParametro 
         Caption         =   "&Parametros"
      End
      Begin VB.Menu MnuLivECF 
         Caption         =   "&PDV-Ecfs/Sat/Nfce"
      End
      Begin VB.Menu LinCte000 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivCte 
         Caption         =   "&Cadastro de Conhecimento de Transportes Eletrônicos"
      End
      Begin VB.Menu LinPos000A 
         Caption         =   "-"
      End
      Begin VB.Menu MnuCombustivel 
         Caption         =   "&Posto de Combustivel"
         Begin VB.Menu MnuCombBomba 
            Caption         =   "&Cadastro de Bombas e Lacres de Bombas"
         End
         Begin VB.Menu MnuCombBico 
            Caption         =   "&Cadastro de Bicos, Intervenções e Movimentação de Estoques"
         End
         Begin VB.Menu MnuCombCombustivel 
            Caption         =   "&Cadastro de Combustíveis e Movimentação de Estoques"
         End
         Begin VB.Menu MnuCombTanque 
            Caption         =   "&Cadastro de Tanques e Movimentação de Estoques"
         End
         Begin VB.Menu LinPos001 
            Caption         =   "-"
         End
         Begin VB.Menu MnuCombVincGems 
            Caption         =   "&Vincular Tanque as GEMS"
         End
      End
      Begin VB.Menu LinPos000B 
         Caption         =   "-"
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
      Begin VB.Menu MnuLinExtemporaneo 
         Caption         =   "-"
      End
      Begin VB.Menu MnuVendaEcfExtemporaneo 
         Caption         =   "&Vendas Extemporâneo"
      End
   End
   Begin VB.Menu MnuLivEst 
      Caption         =   "&Estoque Fiscal"
      Begin VB.Menu MnuLivEstMixFiscal 
         Caption         =   "&Cadastro do Mix Fiscal"
      End
      Begin VB.Menu MnuLivAuditorEstoqueFiscal 
         Caption         =   "&Auditor do Estoque Fiscal"
         Visible         =   0   'False
      End
      Begin VB.Menu LinhaEst 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivEstVerifica 
         Caption         =   "&Verificador Diario das Movimentações"
      End
      Begin VB.Menu LinhaEst02 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivEstLote 
         Caption         =   "&Movimentações"
      End
      Begin VB.Menu LinhaEst03 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivEstAjuste 
         Caption         =   "&Ajuste de Saldos"
      End
   End
   Begin VB.Menu MnuCIAP 
      Caption         =   "&CIAP"
      Begin VB.Menu MnuContPlano 
         Caption         =   "&Plano de Contas Contábil"
      End
      Begin VB.Menu MnuLivCiapTipo 
         Caption         =   "&Tipos"
      End
      Begin VB.Menu MnuLivCiapFator 
         Caption         =   "&Fatores"
      End
      Begin VB.Menu MnuLivCiapCaf 
         Caption         =   "&Bens e Cálculos"
      End
      Begin VB.Menu MnuLivCiapMov 
         Caption         =   "&Movimentação"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuLivCiapIcms 
         Caption         =   "&Valor do Crédito Apurado de Icms"
      End
   End
   Begin VB.Menu MnuLivEfdIcms 
      Caption         =   "&EFD Icms/Ipi"
      Begin VB.Menu MnuLivApur 
         Caption         =   "&Tabelas Auxiliares"
         Begin VB.Menu MnuLivCodApuracao 
            Caption         =   "&Códigos de Apurações Físcais/Sped"
         End
         Begin VB.Menu MnuLivCodBeneficio 
            Caption         =   "&Códigos de Beneficios"
         End
         Begin VB.Menu MnuLivCodApuracaoGia 
            Caption         =   "&Códigos da GIA de Apurações Físcais/Sped"
         End
         Begin VB.Menu MnuLivE115 
            Caption         =   "&Informações Adicionais da Apuração - Valores Declaratórios"
         End
         Begin VB.Menu MnuLivApuracao 
            Caption         =   "&Manutenção e Geração da Apuração de Icms"
         End
      End
      Begin VB.Menu MnuLinhaApu 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivFecp 
         Caption         =   "&Lançamento do FECP"
      End
      Begin VB.Menu LinFecp1 
         Caption         =   "-"
      End
      Begin VB.Menu MnuAuditorSpedFiscal 
         Caption         =   "&Auditor das Movimentações"
      End
      Begin VB.Menu LinCat1 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivDecreto47547 
         Caption         =   "&MG - Decreto 47.547, de 06-12-2018"
      End
      Begin VB.Menu MnuLivCat42Tit 
         Caption         =   "&SP - CAT 42, de 21-05-2018 "
         Begin VB.Menu MnuLivCat42 
            Caption         =   "&Geração do Arquivo Cat 42 SP"
         End
         Begin VB.Menu MnuReinfRelCat42 
            Caption         =   "&Relatório da Cat 42 SP"
         End
      End
      Begin VB.Menu LinCat0 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivRelApur 
         Caption         =   "&Registro de Apuração"
         Begin VB.Menu MnuLivRelApuracaoDifals 
            Caption         =   "&Difal"
            Begin VB.Menu MnuLivRelApuracaoDifal216 
               Caption         =   "&Até 2016"
            End
            Begin VB.Menu MnuLivRelApuracaoDifal 
               Caption         =   "&A partir de 2017"
            End
         End
         Begin VB.Menu MnuLivRelApuracao 
            Caption         =   "Icms"
         End
         Begin VB.Menu MnuLivRelApuracaoIpi 
            Caption         =   "&Ipi"
         End
      End
      Begin VB.Menu LinGerar 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivSped 
         Caption         =   "&Gerar Arquivo"
      End
   End
   Begin VB.Menu MnuEfdContribuicoes 
      Caption         =   "&EFD Contribuições"
      Begin VB.Menu MnuLivPisCofinsCtaContM 
         Caption         =   "&Cadastro de Contas Contábeis Bloco M"
      End
      Begin VB.Menu MnuLivSpedPisCofinsI 
         Caption         =   "&Tabelas de Apuração"
         Begin VB.Menu MnuLivSpedPisCofinsApurPis 
            Caption         =   "&Apuração de Ajustes do Pis/Cofins"
         End
         Begin VB.Menu MnuLivSpedPisCofinsApur 
            Caption         =   "&Apuração de Bases"
         End
         Begin VB.Menu MnuLivSpedPisCofinsBaseCalc 
            Caption         =   "&Código da Base de Cálculo do Crédito"
         End
         Begin VB.Menu MnuLivSpedPisCofinsTipcred 
            Caption         =   "&Código de Tipo do Crédito"
         End
         Begin VB.Menu MnuLivSpedPisCofinsClasCred 
            Caption         =   "&Vínculos de Classe de Crédito"
         End
      End
      Begin VB.Menu MnuLivSpedPisCofinsMov 
         Caption         =   "&Outros Lançamentos"
         Begin VB.Menu MnuLivPisCofins 
            Caption         =   "&Conferência de Débito e Crédito"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovDupF 
            Caption         =   "&Duplicação do Bloco F"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMov0111 
            Caption         =   "&Registro 0111-Receita Bruta Mensal"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMov0120 
            Caption         =   "&Registro 0120-Identificação de Períodos Dispensados"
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
            Caption         =   "&Registro 1100/1500-Controle de Créditos Fiscais"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMov1900 
            Caption         =   "&Registro 1900-Lucro Presumido-Cadastro de Tributação Base"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovC111 
            Caption         =   "&Registros 1010/C111/C489/C890-Processos Referênciados"
         End
         Begin VB.Menu Lin 
            Caption         =   "-"
            Visible         =   0   'False
         End
         Begin VB.Menu MnuLivSpedPisCofinsMov0145 
            Caption         =   "&Registro 0145-Regime de Apuração Sobre a Receita Bruta"
            Visible         =   0   'False
         End
         Begin VB.Menu MnuLivSpedPisCofinsMovP100 
            Caption         =   "&Registro P100-Contribuição Previdenciária-Receitas Mensais"
            Visible         =   0   'False
         End
      End
      Begin VB.Menu MnuAuditorSpedPisCofins 
         Caption         =   "&Auditor das Movimentações"
      End
      Begin VB.Menu MnuLivContribuicoes 
         Caption         =   "&Gerar Arquivo"
      End
   End
   Begin VB.Menu MnuReinf_eSocial 
      Caption         =   "&EFD Reinf/e-Social"
      Begin VB.Menu Mnu_S1250 
         Caption         =   "&e-Social - S-1250-Aquisição de Produção Rural"
      End
      Begin VB.Menu MnuReinfEfd 
         Caption         =   "&Reinf-Escrituração Fiscal Digital de Retenções e Outras Informações Fiscais"
         Begin VB.Menu MnuReinf 
            Caption         =   "&Geração"
         End
         Begin VB.Menu MnuReinfRel 
            Caption         =   "&Relatório de Conferência"
         End
      End
   End
   Begin VB.Menu MnuRelatorio 
      Caption         =   "&Relatórios"
      Begin VB.Menu MnuLivRelCabec 
         Caption         =   "&Apenas Cabeçalhos"
      End
      Begin VB.Menu MnuLivRelCIAP 
         Caption         =   "&CIAP"
         Begin VB.Menu MnuLivRelCIAPDvs 
            Caption         =   "&Diversos"
         End
         Begin VB.Menu MnuLivRelCIAPModB 
            Caption         =   "&Modelo B"
         End
         Begin VB.Menu MnuLivRelCIAPResMes 
            Caption         =   "&Modelo C  (Resumo Mensal)"
         End
      End
      Begin VB.Menu MnuLivRelFecp 
         Caption         =   "&FECP - Fundo de Erradicação e Combate a Pobreza"
      End
      Begin VB.Menu MnuLivDamef 
         Caption         =   "&Damef (Declaração Anual do Movimento Econômico e Fiscal)"
      End
      Begin VB.Menu MnuLivDeclan 
         Caption         =   "&Declan-Ipm (Declaração Anual para o Indice de Participação dos Municípios)"
      End
      Begin VB.Menu MnuLivDirBi 
         Caption         =   "&DIRBI - Declaração de Incentivos, Renúncias, Benefícios e Imunidades de Natureza Tributária"
      End
      Begin VB.Menu MnuLivRelDiv 
         Caption         =   "&Diversos"
         Begin VB.Menu MnuLivRelDivEcf 
            Caption         =   "&Ecfs"
         End
         Begin VB.Menu MnuLivRelDivEntrada 
            Caption         =   "&Entradas"
         End
         Begin VB.Menu MnuLivRelEntrIcmsCfopCst 
            Caption         =   "&Entradas Icms - Cfop x Cst"
         End
         Begin VB.Menu MnuLivRelEntrFornecedor 
            Caption         =   "&Entradas por Fornecedor"
         End
         Begin VB.Menu MnuLivRelDivSaida 
            Caption         =   "&Saídas"
         End
      End
      Begin VB.Menu MnuLivRelECFMapa 
         Caption         =   "&ECF-Mapa Resumo"
      End
      Begin VB.Menu MnuLivEstMovimento 
         Caption         =   "&Estoque Fiscal"
         Begin VB.Menu MnuRelLivEstMovimento 
            Caption         =   "&Diversos"
         End
         Begin VB.Menu MnuRelLivEstInv 
            Caption         =   "&Inventário-LivEstInv"
            Visible         =   0   'False
         End
         Begin VB.Menu MnuLivEstMod3 
            Caption         =   "&Modelo 3"
         End
         Begin VB.Menu MnuLivEstMod7 
            Caption         =   "&Modelo 7"
         End
         Begin VB.Menu MnuLivEstMod7Nori 
            Caption         =   "&Modelo 7-Padrão II"
         End
      End
      Begin VB.Menu MnuLivRelDipam 
         Caption         =   "&Dipam (Declaração para o Índice de Participação dos Municípios)"
      End
      Begin VB.Menu MnuRelLivFatComp 
         Caption         =   "&Faturamento x Compras"
      End
      Begin VB.Menu MnuRelLivMemoSt 
         Caption         =   "&Memória de Cálculo ST (Base Dados Superus)"
      End
      Begin VB.Menu MnuLivRelProdutos 
         Caption         =   "&Produtos Movimentados"
      End
      Begin VB.Menu MnuLivRelEntrada 
         Caption         =   "&Registro de Entradas"
      End
      Begin VB.Menu MnuLivRelSaida 
         Caption         =   "&Registro de Saídas"
      End
      Begin VB.Menu MnuLivRelServico 
         Caption         =   "&Registro de Prestação de Serviços"
      End
      Begin VB.Menu MnuLivRelApuracaoEstorno 
         Caption         =   "&Relatório de Apuração Valores a Estornar Referente Entrada com Icms a Maior"
      End
      Begin VB.Menu MnuEstGemsRetencoesRel 
         Caption         =   "&Relatório de Retenções de Entradas"
      End
      Begin VB.Menu MnuLivRelStFem 
         Caption         =   "&Relatório de Valores de Base de Cálculo/Imposto de St, Fem e  Dedução"
      End
      Begin VB.Menu MnuLivRelCstCfop 
         Caption         =   "&Resumo de Entradas e Saidas Cst x Cfop"
      End
      Begin VB.Menu LinSpd000 
         Caption         =   "-"
      End
      Begin VB.Menu MnuPisCofins 
         Caption         =   "&Sped Contribuições"
         Begin VB.Menu MnuLivRelPisCofins 
            Caption         =   "&Diversos"
         End
         Begin VB.Menu MnuLivRelPisCofinsCfopCst 
            Caption         =   "&Diversos - Cfop x Cst"
         End
         Begin VB.Menu MnuLivRelPisCofinsCfop 
            Caption         =   "&Diversos - Cfop x Tipo de Movimento"
         End
         Begin VB.Menu MnuLivRelPisCofinsEntrada 
            Caption         =   "&Entradas/Saídas (Memória de Calculo)"
         End
         Begin VB.Menu MnuLivRelPisCofinsIsento 
            Caption         =   "&Relatório de Valores de Entradas e Saidas de Produtos"
         End
         Begin VB.Menu MnuLin1 
            Caption         =   "-"
         End
         Begin VB.Menu MnuRelLivPisCofins1050 
            Caption         =   "&Registro 1050- Detalhamento de Ajustes de Base de Cálculo"
         End
         Begin VB.Menu MnuLin2 
            Caption         =   "-"
         End
         Begin VB.Menu MnuRelLivPisCofinsIcms 
            Caption         =   "&Relatório Comparativo de Entradas e Saidas sem Incidência de Icms na Base"
         End
      End
      Begin VB.Menu MnuSpedFiscal 
         Caption         =   "&Sped Fiscal"
         Begin VB.Menu MnuRelLivSped1400 
            Caption         =   "&Registro 1400-Dipam"
         End
         Begin VB.Menu MnuLivCccCartaoRel 
            Caption         =   "&Registro 1600-Cartões"
         End
      End
      Begin VB.Menu LinSpd001 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivRelTermo 
         Caption         =   "&Termos de Abertura e Encerramento"
      End
      Begin VB.Menu MnuLivTribProd 
         Caption         =   "&Tributação de Icms de Produtos"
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
      Begin VB.Menu MnuLivAjCdFiscal 
         Caption         =   "&Ajuste Códigos Fiscais"
      End
      Begin VB.Menu MnuLivAjCdFiscalLin 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivOpeArq 
         Caption         =   "&Arquivos Magnéticos"
         Begin VB.Menu MnuLivDma 
            Caption         =   "D&MA"
         End
         Begin VB.Menu DAPI 
            Caption         =   "&DAPI"
         End
         Begin VB.Menu Gia 
            Caption         =   "&GIA"
            Begin VB.Menu MnuLivGiaRj 
               Caption         =   "Gia - RJ"
            End
            Begin VB.Menu MnuLivGia 
               Caption         =   "Gia - SP"
            End
         End
         Begin VB.Menu MnuLivSintegra 
            Caption         =   "&Sintegra"
         End
         Begin VB.Menu MnuOpeL01 
            Caption         =   "-"
         End
         Begin VB.Menu MnuLivOpeArqTmp 
            Caption         =   "&Portarias e Decretos"
            Begin VB.Menu MnuLivOpeRelCat44 
               Caption         =   "CAT-44 28/03/2008 (Relatório e Gerar Movimento)"
            End
            Begin VB.Menu MnuLivOpeArqCat44 
               Caption         =   "CAT-44 28/03/2008 (Arquivo para Transmissão)"
            End
            Begin VB.Menu MnuLivOpeRelCat44Rec 
               Caption         =   "CAT-44-01/09/2012 (Relatório para Recolhimento)"
            End
            Begin VB.Menu Ln001 
               Caption         =   "-"
            End
            Begin VB.Menu MnuLivDsn 
               Caption         =   "&Declaração do Simples Nacional-Portaria CAT 16/02/2009"
            End
         End
      End
      Begin VB.Menu MnuLivBloqueio 
         Caption         =   "&Bloquear/Desbloquear Manutenção de Registros"
      End
      Begin VB.Menu Linexp 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivOperRxCsv 
         Caption         =   "&Exportação Base Fiscal para o Excel"
      End
      Begin VB.Menu LinhaImportacao 
         Caption         =   "-"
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
      Begin VB.Menu LinhaIntegracao 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLivProtheus 
         Caption         =   "&Integração Protheus"
      End
      Begin VB.Menu Linha001 
         Caption         =   "-"
      End
      Begin VB.Menu MnuCadFornecedorCnpjIe 
         Caption         =   "&Verificar Cep,Cnpj e IE de Fornecedores"
      End
      Begin VB.Menu MnuCadClienteCnpjIe 
         Caption         =   "&Verificar Cep,Cnpj e IE de Clientes/Destinatário"
      End
      Begin VB.Menu Linha002 
         Caption         =   "-"
      End
      Begin VB.Menu MnuVerificaQuery 
         Caption         =   "&Verificar Querys Executadas"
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
Dim UF As String
Private Sub MDIForm_Load()
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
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
    If UsuarioOracle <> "LINNER" Then
        If Desenvolvimento = False Then
            SQL = " SELECT Cnpj FROM   CadEmpresa WHERE  Codigo=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons("Cnpj") <> "00.000.000/0001-91" Then
                If SenhaSuperus(TblWorkEmp("Empresa"), "51") = False Then
                    Ms = "Módulo não autorizado!" + Chr(13)
                    Ms = Ms + "Necessário a liberação da licença no Superus." + Chr(13)
                    MsgBox Ms, vbExclamation, ""
                    Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\Menu.exe"
                    Unload Me
                    Exit Sub
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    '*****************************************************************************************************************************
    SQL = " SELECT Codigo FROM   CadEmpresa WHERE  Codigo='00'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = "INSERT INTO CadEmpresa(Codigo,Nome,Cep)SELECT '00','Nao Cadastrado','00000000' FROM dual" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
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
    If TblCons("UF") = "RJ" Then
        MnuLivGiaRj.Visible = True
        MnuLivGia.Visible = False
    Else
        MnuLivGiaRj.Visible = False
        MnuLivGia.Visible = True
    End If
    If TblCons("UF") = "BA" Then
        MnuLivDma.Visible = True
    Else
        MnuLivDma.Visible = False
    End If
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
        MsgBox "Necessário informar o Regime Tributário" + Chr(13) + "da empresa:" + Ns, vbExclamation, ""
        FrmLivCadEmpresa.Show
        Picture1.Visible = True
        Exit Sub
    End If
    Set TblEmp = Nothing
    '*****************************************************************************************************************************
    Picture1.Visible = True
    '*****************************************************************************************************************************
    NvlGems
    '*****************************************************************************************************************************
    If Desenvolvimento = True Then CmdTeste.Visible = True
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub CmdTeste_Click()
    Transfer = "01/03/2022" + " " + "31/03/2022 AND EMPRESA IN ('01')"
    Close
    On Error Resume Next
   'FrmLivEstMod7Nori.Show
   'FrmVendaEcfExtemporaneo.Show
    FrmLivSpedReinf.Show
   'FrmLivDirBi.Show
End Sub
'*********************************************************************************************************************************
Private Sub MDIForm_Resize()
    CmdSair.Left = MDIForm1.Width - 700
    FraAnalise.Left = -20
    FraAnalise.Top = -100
    FraAnalise.Width = MDIForm1.Width
    LblAnalise.Width = MDIForm1.Width
    LblAnalise.Top = 100
    LblAnalise.Left = 20
    LblAnalise.Height = FraAnalise.Height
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
Private Sub MnuCadEmpresa_Click()
    FrmCadEmpresa.Show
End Sub
Private Sub MnuLivCadEmpresa_Click()
    FrmLivCadEmpresa.Show
End Sub

Private Sub MnuRelLivPisCofins1050_Click()
    FrmRelLivPisCofins1050.Show
End Sub
'*************************************************************************************
Private Sub MnuRelLivPisCofinsIcms_Click()
    FrmRelLivPisCofinsIcms.Show
End Sub

'*************************************************************************************
Private Sub MnuVincEmpresa_Click()
    FrmVinculoEmpresa.Show
End Sub
Private Sub MnuCadastroContabilista_Click()
    FrmCadContabilista.Show
End Sub
Private Sub MnuLivDma_Click()
    FrmLivDMA.Show
End Sub
Private Sub MnuLivGia_Click()
    FrmLivGia.Show
End Sub
Private Sub MnuLivGiaRj_Click()
    FrmLivGiaRJ.Show
End Sub
Private Sub MnuLivOperLibSuperus_Click()
    On Error Resume Next
    frmLivOperLibSuperus.Show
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
'*************************************************************************************
Private Sub MnuRelLivFatComp_Click()
    On Error Resume Next
    FrmLivRelFatComp.Show
End Sub
'*************************************************************************************
Private Sub MnuRelLivMemoSt_Click()
    On Error Resume Next
    FrmLivRelMemoSt.Show
End Sub
'*************************************************************************************
Private Sub CmdLivSpedPisCofins_Click()
   On Error Resume Next
   FrmLivSpedPisCofins.Show
End Sub
Private Sub CmdLivSpedPisCofins_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do Sped PisCofins"
   StatusBar1.Panels(1).Picture = CmdLivSpedPisCofins.Picture
End Sub
Private Sub Mnu_S1250_Click()
    On Error Resume Next
    FrmESocialS1250.Show
End Sub
Private Sub MnuReinf_Click()
    FrmLivSpedReinf.Show
End Sub
Private Sub CmdLivSpedReinf_Click()
    FrmLivSpedReinf.Show
End Sub
Private Sub CmdLivSpedReinf_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do Sped Reinf"
   StatusBar1.Panels(1).Picture = CmdLivSpedReinf.Picture
End Sub
Private Sub MnuReinfRelCat42_Click()
    FrmReinfRelCat42.Show
End Sub
Private Sub MnuReinfRel_Click()
    FrmLivSpedReinfRel.Show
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
Private Sub MnuLivSpedPisCofinsMov0120_Click()
    On Error Resume Next
    FrmLivSpedPisCofins0120.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovC111_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsC111.Show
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
Private Sub MnuLivSpedPisCofinsMov1900_Click()
    On Error Resume Next
    FrmLivSpedPisCofins1900.Show
End Sub
Private Sub MnuLivSpedPisCofinsClasCred_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsClasCred.Show
End Sub
'*************************************************************************************
Private Sub MnuLivPisCofinsCtaContM_Click()
    FrmLivPisCofinsCtaContM.Show
End Sub
'*************************************************************************************
Private Sub MnuLivSpedPisCofinsMov0145_Click()
    On Error Resume Next
    FrmLivSpedPisCofins0145.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovP100_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsP100.Show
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
'***************************   CHAMADAS DE PROGRAMAS  ********************************
'*************************************************************************************
'*************************************************************************************
Private Sub MnuLivCodApuracaoGia_Click()
    FrmLivCodApuracaoGia.Show
End Sub
'*************************************************************************************
Private Sub MnuLivE115_Click()
    FrmLivE115.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCodApuracao_Click()
    FrmLivCodApuracao.Show
End Sub
Private Sub MnuLivCodBeneficio_Click()
    FrmLivCodBeneficio.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCFOP_Click()
    FrmLivCFOP.Show
End Sub
'*************************************************************************************
Private Sub MnuLivECF_Click()
    FrmLivEcf.Show
End Sub
'*************************************************************************************
Private Sub MnuLivApuracao_Click()
    FrmLivResumoApuracao.Show
End Sub
'*************************************************************************************
Private Sub MnuLivFecp_Click()
    FrmLivFecp.Show
End Sub
'*************************************************************************************
Private Sub MnuAuditorSpedFiscal_Click()
    FrmLivAuditorSpedFiscal.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDecreto47547_Click()
    FrmLivDecreto47547.Show
End Sub
Private Sub MnuLivCat42_Click()
    FrmLivCat42.Show
End Sub
Private Sub MnuCadCentro_Click()
    FrmCadCCusto.Show
End Sub
'*************************************************************************************
Private Sub MnuCadGrupo_Click()
    FrmCadCCustoGrupo.Show
End Sub
'*************************************************************************************
Private Sub MnuCadMunicipios_Click()
    FrmCadMunicipio.Show
End Sub
'*************************************************************************************
Private Sub MnuCepPadrao_Click()
    FrmCepPadrao.Show
End Sub
'*************************************************************************************
Private Sub MnuCep_Click()
    FrmCep.Show
End Sub
'*************************************************************************************
Private Sub CmdLivCiapCaf_Click()
    FrmLivCiapCaf.Show
End Sub
Private Sub CmdLivCiapCaf_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Cadastro do Ciap Bens e Calculos"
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
Private Sub MnuContPlano_Click()
    FrmContPlano.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCiapTipo_Click()
    FrmLivCiapTipo.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCiapIcms_Click()
    FrmLivCiapIcms.Show
End Sub
'*************************************************************************************
Private Sub MnuCadDestinatario_Click()
    FrmCadDestinatario.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDepartamento_Click()
    FrmLivDepartamento.Show
End Sub
'*************************************************************************************
Private Sub MnuCadFornecedor_Click()
    FrmCadFornecedor.Show
End Sub
'*************************************************************************************
Private Sub MnuCobDocTipo_Click()
    FrmCobDocTipo.Show
End Sub
'*************************************************************************************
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
Private Sub MnuVendaEcfExtemporaneo_Click()
    FrmVendaEcfExtemporaneo.Show
End Sub
'*************************************************************************************
'********************** CONHECIMENTO DE TRANSPORTE ELETRONICO ************************
'*************************************************************************************
Private Sub MnuLivCte_Click()
    FrmLivCte.Show
End Sub
'*************************************************************************************
'********************** POSTO COMBUSTIVEL ********************************************
'*************************************************************************************
Private Sub MnuCombBico_Click()
     FrmCombBico.Show
End Sub
'*************************************************************************************
Private Sub MnuCombBomba_Click()
    FrmCombBomba.Show
End Sub
'*************************************************************************************
Private Sub MnuCombTanque_Click()
    FrmCombTanque.Show
End Sub
'*************************************************************************************
Private Sub MnuCombCombustivel_Click()
    FrmCombCombustivel.Show
End Sub
'*************************************************************************************
Private Sub MnuCombVincGems_Click()
    FrmCombVincGems.Show
End Sub
'*************************************************************************************
'*************************************************************************************
'*************************************************************************************
Private Sub MnuLivSTributaria_Click()
    FrmLivSTributaria.Show
End Sub
'*************************************************************************************
Private Sub MnuLivParametro_Click()
    FrmLivParametro.Show
End Sub
'*************************************************************************************
Private Sub MnuLivPis_Click()
    FrmLivPis.Show
End Sub
'*************************************************************************************
Private Sub MnuLivPisCofinsForPro_Click()
    FrmLivPisCofinsForPro.Show
End Sub
'*************************************************************************************
Private Sub MnuLivPisCofinsPauta_Click()
    FrmLivPisCofinsPauta.Show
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
Private Sub MnuLivRelApuracaoDifal216_Click()
   FrmLivRelApuracaoDifal2016.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelApuracaoDifal_Click()
   FrmLivRelApuracaoDifal.Show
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
Private Sub CmdLivRelApuracaoIpi_Click()
    FrmLivRelApuracaoIpi.Show
End Sub
Private Sub CmdLivRelApuracaoIpi_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Registro de ApuracaoIpi"
   StatusBar1.Panels(1).Picture = CmdLivRelApuracaoIpi.Picture
End Sub
Private Sub MnuLivRelApuracaoIpi_Click()
    FrmLivRelApuracaoIpi.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelApuracaoEstorno_Click()
    FrmLivRelApuracaoEstorno.Show
End Sub
'*************************************************************************************
Private Sub MnuEstGemsRetencoesRel_Click()
    FrmEstGemsRetencoesRel.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelStFem_Click()
    FrmLivRelStFem.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCstCfop_Click()
    FrmLivRelCstCfop.Show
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
Private Sub MnuLivRelServico_Click()
    FrmLivRelServico.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelProdutos_Click()
    FrmLivRelProdutos.Show
End Sub
'*************************************************************************************
'***************************   ESTOQUES   ********************************************
'*************************************************************************************
Private Sub MnuLivProdutoAgrupar_Click()
    FrmLivProdutoAgrupar.Show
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
Private Sub MnuLivEstMixFiscal_Click()
    On Error Resume Next
    FrmLivEstMixFiscal.Show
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
Private Sub MnuLivEstVerifica_Click()
    FrmLivEstVerifica.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstLote_Click()
    FrmLivEstLote.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstAjuste_Click()
    On Error Resume Next
    FrmLivEstGemsEfetEstoque.Show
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
Private Sub MnuLivOperRxCsv_Click()
    FrmLivOperRxCsv.Show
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
Private Sub MnuLivTxPedidoDos_Click()
    FrmLivTxPedidoDos.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCabec_Click()
    FrmLivRelCabec.Show
End Sub
'*************************************************************************************
Private Sub MnuRelLivSped1400_Click()
    FrmLivRelSped1400.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCccCartaoRel_Click()
     FrmLivRelCccCartao.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCartaCorrecao_Click()
    FrmLivRelCartaCorrecao.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCiapDvs_Click()
    FrmLivRelCiapDvs.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCiapModB_Click()
    FrmLivRelCiapModB.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCiapResMes_Click()
    FrmLivRelCiapResMes.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelFecp_Click()
    FrmLivRelFecp.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDamef_Click()
    FrmLivDamef.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDeclan_Click()
    FrmLivDeclan.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDirBi_Click()
    FrmLivDirBi.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelTermo_Click()
    FrmLivTermo.Show
End Sub
'*************************************************************************************
Private Sub MnuLivTribProd_Click()
    FrmRelLivTribProd.Show
End Sub
'*************************************************************************************
Private Sub MnuLivAuditorEstoqueFiscal_Click()
    FrmLivAuditorEstoqueFiscal.Show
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
Private Sub MnuLivRelECFMapaSel_Click()
    FrmLivRelEcfMapaSel.Show
End Sub
'*************************************************************************************
Private Sub MnuRelLivEstMovimento_Click()
    FrmRelLivEstMovimento.Show
End Sub
'*************************************************************************************.
Private Sub MnuRelLivEstInv_Click()
    FrmRelLivEstInv.Show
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
Private Sub MnuLivEstMod7Nori_Click()
     FrmLivEstMod7Nori.Show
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
Private Sub MnuLivRelEntrIcmsCfopCst_Click()
   FrmLivRelEntrIcmsCfopCst.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelEntrFornecedor_Click()
    FrmLivRelEntrFornecedor.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelDivSaida_Click()
    FrmLivRelDiversosSaida.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofins_Click()
    FrmLivRelPisCofins.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofinsCfopCst_Click()
    FrmLivRelPisCofinsCfopCst.Show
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
    If UF = "RJ" Then
       FrmLivGiaRJ.Show
    Else
       FrmLivGia.Show
    End If
End Sub
Private Sub CmdLivGIA_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração da GIA"
   StatusBar1.Panels(1).Picture = CmdLivGia.Picture
End Sub
'*************************************************************************************
Private Sub CmdLivNfPta_Click()
    FrmLivEstLote.Show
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
Private Sub MnuLivSped_Click()
   On Error Resume Next
   FrmLivSped.Show
End Sub
Private Sub MnuAuditorSpedPisCofins_Click()
   On Error Resume Next
   FrmLivAuditorSpedPisCofins.Show
End Sub
Private Sub MnuLivContribuicoes_Click()
'*************************************************************************************
    On Error Resume Next
    FrmLivSpedPisCofins.Show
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
Private Sub MnuLivOpeRelCat44Rec_Click()
   On Error Resume Next
   FrmLivOpeRelCat44Rec.Show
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
Private Sub Mnusobre_Click()
    FrmSobre.Show
End Sub
Private Sub MnuNoVersao_Click()
    FrmNoVersao.Show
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
'*************************************************************************************
Private Sub MnuLivProtheus_Click()
    FrmLivProtheus.Show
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
Private Sub MnuVerificaQuery_Click()
    FrmVerificaQueryLivro.Show
End Sub
'*************************************************************************************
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
    '*********************************************************************************
    On Error Resume Next
    '*********************************************************************************
    Transfer = "AJUSTAR"
    '*********************************************************************************
    FrmLivAjusteViewFiscais.Show
    '*********************************************************************************
End Sub
Private Sub CmdLivAjOnLine_Click()
    '*********************************************************************************
    On Error Resume Next
    '*********************************************************************************
    Transfer = "AJUSTAR"
    '*********************************************************************************
    FrmLivAjusteViewFiscais.Show
    '*********************************************************************************
End Sub
Private Sub CmdLivAjOnLine_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Ajuste On Line"
   StatusBar1.Panels(1).Picture = CmdLivAjOnLine.Picture
End Sub
'*************************************************************************************
Private Sub MnuLivAjCdFiscal_Click()
    FrmLivAjCdFiscal.Show
End Sub
'*************************************************************************************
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
    ServerOk = ""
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




