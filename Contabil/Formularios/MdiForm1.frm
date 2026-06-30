VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H00FFFFFF&
   Caption         =   "-"
   ClientHeight    =   6495
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   11865
   Icon            =   "MdiForm1.frx":0000
   LinkTopic       =   "MDIForm1"
   LockControls    =   -1  'True
   ScrollBars      =   0   'False
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   11805
      TabIndex        =   6
      Top             =   0
      Width           =   11865
      Begin VB.Timer Timer1 
         Interval        =   500
         Left            =   12390
         Top             =   60
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   525
         Left            =   11280
         TabIndex        =   4
         ToolTipText     =   "Abandonar o Sistema"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":030A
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
         Picture         =   "MdiForm1.frx":0624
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
         Picture         =   "MdiForm1.frx":093E
      End
      Begin Threed.SSCommand CmdContPlano 
         Height          =   525
         Left            =   420
         TabIndex        =   2
         ToolTipText     =   "Cadastro de Plano de Contas"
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
         Picture         =   "MdiForm1.frx":1218
      End
      Begin Threed.SSCommand CmdContLancamento 
         Height          =   525
         Left            =   1200
         TabIndex        =   3
         ToolTipText     =   "Lançamentos Contábeis"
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
         Picture         =   "MdiForm1.frx":1AF2
      End
      Begin Threed.SSCommand CmdContImportacao 
         Height          =   525
         Left            =   800
         TabIndex        =   8
         ToolTipText     =   "Importações de Lançamentos Contábeis"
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
         Picture         =   "MdiForm1.frx":23CC
      End
      Begin Threed.SSCommand CmdContBalancete 
         Height          =   525
         Left            =   1600
         TabIndex        =   9
         ToolTipText     =   "Balanços e Balancetes Contábeis"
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
         Picture         =   "MdiForm1.frx":26E6
      End
      Begin Threed.SSCommand CmdContDiario 
         Height          =   525
         Left            =   2000
         TabIndex        =   10
         ToolTipText     =   "Diários Contábeis"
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
         Picture         =   "MdiForm1.frx":2FC0
      End
      Begin Threed.SSCommand CmdContRazao 
         Height          =   525
         Left            =   2400
         TabIndex        =   11
         ToolTipText     =   "Razões Contábeis"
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
         Picture         =   "MdiForm1.frx":389A
      End
      Begin Threed.SSCommand CmdContEfetivacao 
         Height          =   525
         Left            =   4400
         TabIndex        =   12
         ToolTipText     =   "Bloqueio-Efetivação dos Lançamentos"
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
         Picture         =   "MdiForm1.frx":4174
      End
      Begin Threed.SSCommand CmdContAjuste 
         Height          =   525
         Left            =   0
         TabIndex        =   13
         ToolTipText     =   "Ajuste de Saldos dos Lançamentos"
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
         Picture         =   "MdiForm1.frx":4A4E
      End
      Begin Threed.SSCommand CmdContLancamentoRel 
         Height          =   525
         Left            =   2800
         TabIndex        =   14
         ToolTipText     =   "Relatórios dos Lançamentos"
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
         Picture         =   "MdiForm1.frx":4D68
      End
      Begin Threed.SSCommand CmdContImportacaoApu 
         Height          =   525
         Left            =   3200
         TabIndex        =   15
         ToolTipText     =   "Fechamento Mensal - Apuração de Resultado (Geral)"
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
         Picture         =   "MdiForm1.frx":5082
      End
      Begin Threed.SSCommand CmdContImportacaoApuCC 
         Height          =   525
         Left            =   3600
         TabIndex        =   17
         ToolTipText     =   "Fechamento Mensal - Apuração de Resultado (Centro de Custo)"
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
         Picture         =   "MdiForm1.frx":539C
      End
      Begin Threed.SSCommand CmdContSped 
         Height          =   525
         Left            =   4800
         TabIndex        =   18
         ToolTipText     =   "Sped Contábil"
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
         Picture         =   "MdiForm1.frx":56B6
      End
      Begin Threed.SSCommand CmdContFCont 
         Height          =   525
         Left            =   3990
         TabIndex        =   19
         ToolTipText     =   "FCont"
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
         Picture         =   "MdiForm1.frx":5F90
      End
      Begin Threed.SSCommand CmdContSpedEcf 
         Height          =   525
         Left            =   5220
         TabIndex        =   20
         ToolTipText     =   "Sped ECF"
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
         Picture         =   "MdiForm1.frx":686A
      End
      Begin VB.Image ImgOk 
         Height          =   480
         Left            =   15720
         Picture         =   "MdiForm1.frx":7144
         Top             =   120
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image ImgNao 
         Height          =   480
         Left            =   15210
         Picture         =   "MdiForm1.frx":744E
         Top             =   120
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image Img 
         Height          =   480
         Left            =   14700
         Picture         =   "MdiForm1.frx":7758
         Top             =   120
         Visible         =   0   'False
         Width           =   480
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
         Left            =   10020
         TabIndex        =   16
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
         TabIndex        =   7
         Top             =   90
         Width           =   1335
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8430
         Picture         =   "MdiForm1.frx":7A62
         Top             =   30
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image Image2 
         Height          =   480
         Left            =   0
         Picture         =   "MdiForm1.frx":7D6C
         Top             =   0
         Visible         =   0   'False
         Width           =   480
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   6120
      Width           =   11865
      _ExtentX        =   20929
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   6598
            MinWidth        =   6175
            Picture         =   "MdiForm1.frx":8076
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
            TextSave        =   "16/06/2026"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "15:55"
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
   Begin VB.Menu MnuArq 
      Caption         =   "&Arquivo"
      Begin VB.Menu MnuSair 
         Caption         =   "&Sair"
      End
   End
   Begin VB.Menu MnuCad 
      Caption         =   "&Cadastros"
      Begin VB.Menu MnuContVinc 
         Caption         =   "&Auxiliares"
         Begin VB.Menu MnuCadBanco 
            Caption         =   "&Bancos"
         End
         Begin VB.Menu MnuCenCusto 
            Caption         =   "&Centro de Custo"
            Begin VB.Menu MnuCadCCusto 
               Caption         =   "C&adastro"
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
         Begin VB.Menu MnuContabilista 
            Caption         =   "&Contabilista"
         End
         Begin VB.Menu MnuCadFornecedor 
            Caption         =   "&Fornecedores"
         End
         Begin VB.Menu MnuContNatureza 
            Caption         =   "&Natureza da Conta"
         End
         Begin VB.Menu MnuContSigla 
            Caption         =   "&Siglas de Lançamentos"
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
      Begin VB.Menu MnuContPlano 
         Caption         =   "&Cadastro do Plano de Contas"
      End
      Begin VB.Menu MnuContSpedPlanoRef 
         Caption         =   "&Cadastro de Tabelas  Referênciais"
         Begin VB.Menu MnuContSpedPlano 
            Caption         =   "& Plano de Contas Referêncial-FCont"
         End
         Begin VB.Menu MnuContSpedEcfPlano 
            Caption         =   "& Plano de Contas Referêncial-Sped Contabil e  Ecf"
         End
         Begin VB.Menu ml001 
            Caption         =   "&Tabelas Dinâmicas"
            Begin VB.Menu MnuContXls 
               Caption         =   "&Gerar Tabela de Atualização"
            End
            Begin VB.Menu Linx1 
               Caption         =   "-"
            End
            Begin VB.Menu MnuContSpedTabDinamica 
               Caption         =   "&Tabela Dinâmica-Composição de Custos (L210)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaIR 
               Caption         =   "&Tabela Dinâmica-Imposto de Renda (M300A)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPJ 
               Caption         =   "&Tabela Dinâmica-Pessoa Juridica (M350A)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPres 
               Caption         =   "&Tabela Dinâmica-Presumido (P200)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPrIr 
               Caption         =   "&Tabela Dinâmica-Presumido-Imposto de Renda (P300)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPrCs 
               Caption         =   "&Tabela Dinâmica-Presumido-Base Calculo CSLL (P400)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPrCsll 
               Caption         =   "&Tabela Dinâmica-Presumido-Calculo CSLL (P500)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaN500 
               Caption         =   "&Tabela Dinâmica-Lalur-Base de Cálculo do Irpj sobre o Lucro (N500)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaLalurIR 
               Caption         =   "&Tabela Dinâmica-Lalur-Imposto de Renda (N630)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaLacsIR 
               Caption         =   "&Tabela Dinâmica-Lacs-Imposto de Renda (N650)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaN620 
               Caption         =   "&Tabela Dinâmica-Cálculo do IRPJ Mensal por Estimativa (N620)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaN660 
               Caption         =   "&Tabela Dinâmica-Cálculo da CSLL Mensal por Estimativa (N660)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaN670 
               Caption         =   "&Tabela Dinâmica-Cálculo da CSLL Com Base no Lucro Real (N670)"
            End
         End
         Begin VB.Menu MLD002 
            Caption         =   "&Valores Diretos aos Blocos"
            Begin VB.Menu MnuContSpedEcfN620 
               Caption         =   "&Cálculo do IRPJ Mensal por Estimativa (N620)"
            End
            Begin VB.Menu MnuContSpedEcfN500 
               Caption         =   "&Base de Cálculo do IRPJ Sobre o Lucro Real (N500)"
            End
            Begin VB.Menu MnuContSpedEcfN660 
               Caption         =   "&Cálculo da CSLL Mensal por Estimativa (N660)"
            End
            Begin VB.Menu MnuContSpedEcfN670 
               Caption         =   "&Cálculo da CSLL Com Base no Lucro Real (N670)"
            End
            Begin VB.Menu MnuContSpedEcfSocioEmp 
               Caption         =   "&Cadastro de Sócios por Empresa (Y600)"
            End
            Begin VB.Menu MnuContSpedEcfY671 
               Caption         =   "&Outras InFormações (Lucro Real)  (Y671)"
            End
            Begin VB.Menu MnuContSpedEcfY672 
               Caption         =   "&Outras InFormações (Lucro Presumido)  (Y672)"
            End
         End
         Begin VB.Menu ml002 
            Caption         =   "&Vinculos"
            Begin VB.Menu MnuContSpedTabDinamicaVinc 
               Caption         =   "&Vincular Plano de Contas a Tabela Dinâmica-Composição de Custos (L210)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaIRVinc 
               Caption         =   "&Vincular Plano de Contas a Tabela Dinâmica-Imposto de Renda (M300A)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPJVinc 
               Caption         =   "&Vincular Plano de Contas a Tabela Dinâmica-Pessoa Juridica (M350A)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPresVinc 
               Caption         =   "&Vincular Plano de Contas a Tabela Dinâmica-Presumido (P200)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPrIrVinc 
               Caption         =   "&Vincular Plano de Contas a Tabela Dinâmica-Presumido IR (P300)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPrCsVinc 
               Caption         =   "&Vincular Plano de Contas a Tabela Dinâmica-Presumido-BC CSLL (P400)"
            End
            Begin VB.Menu MnuContSpedTabDinamicaPrCsllVinc 
               Caption         =   "&Vincular Plano de Contas a Tabela Dinâmica-Presumido-CSLL (P500)"
            End
            Begin VB.Menu MnuContPlanoVincLalurLacs 
               Caption         =   "&Vincular Plano de Contas a Contas do e-Lalur e e-Lacs"
            End
            Begin VB.Menu MnuContSpedEcfPlanoVinc 
               Caption         =   "&Vincular Plano de Contas a Tabela  Referêncial-Ecf"
            End
         End
      End
      Begin VB.Menu ContPlano 
         Caption         =   "&Contas Contábeis Vinculadas"
         Begin VB.Menu MnuContApuracao 
            Caption         =   "&Apuração de Resultado"
         End
         Begin VB.Menu MnuContForCliGrupo 
            Caption         =   "&Cadastro de Grupos de Fornecedores e Clientes"
         End
         Begin VB.Menu MnuContDocApres 
            Caption         =   "&Documentos a Apresentar"
         End
         Begin VB.Menu MnuContEstFiscal 
            Caption         =   "&Estoque Fiscal"
         End
         Begin VB.Menu MnuContFolha 
            Caption         =   "&Eventos da Folha de Pagamento"
         End
         Begin VB.Menu MnuContFolhaEmpresa 
            Caption         =   "&Eventos da Folha de Pagamento (Avulso/Tomadores/ProLabore)"
         End
         Begin VB.Menu MnuContCaf 
            Caption         =   "&Eventos do Patrimônio"
         End
         Begin VB.Menu MnuContPisCofins 
            Caption         =   "&Eventos do Pis e Cofins"
         End
         Begin VB.Menu MnuContI157 
            Caption         =   "&Plano de Contas Anterior -I157"
         End
         Begin VB.Menu MnuContRateio 
            Caption         =   "&Rateio"
         End
         Begin VB.Menu MnuFinTipoJurDesc 
            Caption         =   "&Tipos Movimento Juros/Multas e Descontos"
         End
         Begin VB.Menu MnuContSetor 
            Caption         =   "&Vendas por Setor"
         End
      End
      Begin VB.Menu MnuContHistorico 
         Caption         =   "&Históricos"
      End
      Begin VB.Menu LCad001 
         Caption         =   "-"
      End
      Begin VB.Menu MnuContIrCsll 
         Caption         =   "&Ir e Csll"
      End
      Begin VB.Menu LCad002 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLalur 
         Caption         =   "&Lacs e Lalur"
         Begin VB.Menu MnuContLalurCfg 
            Caption         =   "&Configuração"
         End
         Begin VB.Menu MnuContLacs 
            Caption         =   "&Lacs"
         End
         Begin VB.Menu MnuContLalur 
            Caption         =   "&Lalur"
         End
      End
   End
   Begin VB.Menu MnuContCus 
      Caption         =   "&Custo"
      Begin VB.Menu MnuContCusCriterio 
         Caption         =   "&Critérios de Rateios"
      End
      Begin VB.Menu MnuContCusGrupo 
         Caption         =   "&Grupos de Rateios"
      End
      Begin VB.Menu MnuContCusRateio 
         Caption         =   "&Formas de  Rateio"
      End
      Begin VB.Menu MnuContCusTipoMovimento 
         Caption         =   "&Vinculo de Tipos de Movimentos"
      End
   End
   Begin VB.Menu MnuMovimentacao 
      Caption         =   "&Lançamentos"
      Begin VB.Menu MnuContLancamento 
         Caption         =   "&Digitação Individual"
      End
      Begin VB.Menu MnuContExclusaoLct 
         Caption         =   "&Exclusao de Lançamentos"
      End
      Begin VB.Menu MnuContExclusao 
         Caption         =   "&Exclusao de Lotes"
      End
      Begin VB.Menu MnuContImpApu 
         Caption         =   "&Fechamento Apuração"
         Begin VB.Menu MnuContImportacaoApuCC 
            Caption         =   "&Centro de Custos"
         End
         Begin VB.Menu MnuContImportacaoApu 
            Caption         =   "&Geral"
            Visible         =   0   'False
         End
         Begin VB.Menu MnuContAbrirDRE 
            Caption         =   "Reabrir DRE"
         End
      End
      Begin VB.Menu MnuContRateioLanc 
         Caption         =   "&Gerador dos Rateios"
      End
   End
   Begin VB.Menu MnuOperacional 
      Caption         =   "&Operacionais"
      Begin VB.Menu MnuContAjuste 
         Caption         =   "&Ajuste de Saldos"
      End
      Begin VB.Menu MnuOpeArq 
         Caption         =   "&Arquivos Eletrônicos"
         Begin VB.Menu MnuContRazaoCsv 
            Caption         =   "&Arquivo Csv / Excel - Razão Analítico"
         End
         Begin VB.Menu MnuLn000 
            Caption         =   "-"
         End
         Begin VB.Menu MnuContDiarioMag 
            Caption         =   "&Diario Magnético"
         End
         Begin VB.Menu MnuContLayOutSRF068 
            Caption         =   "&SRF 068"
         End
         Begin VB.Menu MnuContIn11683 
            Caption         =   "&I.Norm-11683/08-Após a MP 449/08-Balanço Patrimonial"
         End
         Begin VB.Menu MnuContDirar 
            Caption         =   "&I.Norm-Inss/Dc-87 (27/03/03)-SINCO-V:1.06"
            Begin VB.Menu MnuContLayOutINSS 
               Caption         =   "&Contabilidade I.Norm.Decreto-87-V:1.06"
            End
         End
         Begin VB.Menu MnuContFCont 
            Caption         =   "FCont"
         End
         Begin VB.Menu MnuContSped 
            Caption         =   "&Sped Contábil"
         End
         Begin VB.Menu MnuContSpedEcf 
            Caption         =   "&Sped ECF"
         End
      End
      Begin VB.Menu MnuAuditorContabil 
         Caption         =   "&Auditor das Movimentações"
      End
      Begin VB.Menu MnuContEfetivacao 
         Caption         =   "&Bloqueio-Efetivação dos Lançamentos"
      End
      Begin VB.Menu MnuContEfetivacaoCta 
         Caption         =   "&Bloqueio-Efetivação dos Lançamentos por Conta"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu MnuContImportacao 
         Caption         =   "&Importação de Lançamentos de Sistemas Integrados"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu MnuContSosNum 
         Caption         =   "&S.O.S.  Numeração de Lancamentos"
      End
      Begin VB.Menu MnuContFinNovamente 
         Caption         =   "&Liberar Lançamentos do Financeiro para Carregar Novamente"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu MnuContTravamento 
         Caption         =   "&Travamento de Sistema-Considerar Lançado "
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu MnuContTrocaClass 
         Caption         =   "&Troca de Classificações Base Lote"
      End
      Begin VB.Menu MnuContBloqueio 
         Caption         =   "&Encerramento Global dos Movimentos Contábeis {Bloqueio}"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu LinOper 
         Caption         =   "-"
      End
      Begin VB.Menu MnuContOperTxRx 
         Caption         =   "Integração com Terceiros"
         Begin VB.Menu MnuContOperTxRxGrupo 
            Caption         =   "&Cadastro de Grupos"
         End
         Begin VB.Menu MnuContOperTx 
            Caption         =   "&Exportação"
            Enabled         =   0   'False
            Visible         =   0   'False
            Begin VB.Menu MnuContOperTxSuperus 
               Caption         =   "&Superus"
            End
         End
         Begin VB.Menu MnuContOperRx 
            Caption         =   "&Importação"
            Begin VB.Menu MnuContOperRxSuperus 
               Caption         =   "&Superus"
            End
         End
      End
      Begin VB.Menu LinLog 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLog 
         Caption         =   "&Log de Movimentação de Lançamentos"
      End
      Begin VB.Menu LinLin 
         Caption         =   "-"
      End
      Begin VB.Menu MnuLiberar 
         Caption         =   "&Liberação técnica de importação e lançamentos "
      End
   End
   Begin VB.Menu MnuRelatorio 
      Caption         =   "&Relatórios"
      Begin VB.Menu MnuContBalancete 
         Caption         =   "&Balanços e Balancetes"
      End
      Begin VB.Menu MnuContCmv 
         Caption         =   "&CMV (Custo de Mercadoria Vendida)"
      End
      Begin VB.Menu MnuContDctf 
         Caption         =   "&DCTF (Declaração de Débitos e Créditos Tributários Federais)"
      End
      Begin VB.Menu MnuContDiario 
         Caption         =   "&Diários"
      End
      Begin VB.Menu MnuContDlpa 
         Caption         =   "&DLPA (Demonstrativo de Lucros ou Prejuizos Acumulados)"
      End
      Begin VB.Menu MnuContDmpl 
         Caption         =   "&DMPL (Demonstrativo de Mutações do Patrimônio Líquido)"
      End
      Begin VB.Menu MnuContDemonstrativo 
         Caption         =   "&DRE (Demonstrativo Resultado do Exercício)"
      End
      Begin VB.Menu MnuContEconomico 
         Caption         =   "&Econômico das Análises Financeiras"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuContFaturamentoRel 
         Caption         =   "&Faturamento Anual"
      End
      Begin VB.Menu MnuRelLivFatComp 
         Caption         =   "&Faturamento x Compras"
      End
      Begin VB.Menu MnuContLancamentoRel 
         Caption         =   "&Lançamentos Contábeis"
      End
      Begin VB.Menu MnuContPlanoRel 
         Caption         =   "&Plano de Contas"
      End
      Begin VB.Menu MnuContRazao 
         Caption         =   "&Razões Auxiliares"
      End
      Begin VB.Menu MnuContTermo 
         Caption         =   "&Termos de Abertura e Encerramento"
      End
      Begin VB.Menu Ln001 
         Caption         =   "-"
      End
      Begin VB.Menu MnuContCtsForn 
         Caption         =   "&Contas com CnpjCpf de Fornecedores Zerados"
      End
   End
   Begin VB.Menu MnuMenu 
      Caption         =   "&Menu"
   End
   Begin VB.Menu MnuAjuda 
      Caption         =   "A&juda"
      Begin VB.Menu MnuSobre 
         Caption         =   "&Sobre"
      End
      Begin VB.Menu MunNoVersao 
         Caption         =   "&Nota de Versão"
      End
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Ativar As String
Dim Sair As Boolean
Private Sub MDIForm_Load()
  '*****************************************************************************************************************************
    VersionPro = "11.01.09"
    '*****************************************************************************************************************************
    AtivarMdi
    '*****************************************************************************************************************************
    Picture1.Visible = False
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Show: DoEvents
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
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
    If Desenvolvimento = False Then
        SQL = " SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons("Cnpj") <> "00.000.000/0001-91" Then
            If SenhaSuperus(TblWorkEmp("Empresa"), "52") = False Then
                Ms = "Módulo não autorizado!" + Chr(13) + Chr(13)
                Ms = Ms + "Necessário a liberação" + Chr(13) + "da licença no Superus." + Chr(13)
                MsgBox Ms, vbExclamation, ""
                Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\Menu.Exe"
                Unload Me
                Exit Sub
            End If
        End If
        Set TblCons = Nothing
    End If
    '*****************************************************************************************************************************
    SQL = "SELECT CEP FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Cep = TblCons("CEP")
    SQL = "SELECT UF FROM CEP WHERE Codigo = " + MSqlStr(Cep)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Ms = "O Cep (" + Cep + ") informado no cadastro de empresa não existe cadastrado." + Chr(13) + Chr(13)
        Ms = Ms + "Necessário importar os dados cadastrais." + Chr(13)
        MsgBox Ms, vbExclamation, ""
        FrmLivOperRxSuperus.Show
        Picture1.Visible = True
        Exit Sub
    End If
    UF = TblCons("UF")
    '*****************************************************************************************************************************
    Ns = ""
    SQL = "SELECT LC.Codigo, E.Fantasia FROM LivCadEmpresa LC, CadEmpresa E" + Chr(13)
    SQL = SQL + "WHERE LC.Codigo = E.Codigo" + Chr(13)
    SQL = SQL + "  AND LC.RegApur IS NULL" + Chr(13)
    SQL = SQL + "  AND LC.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "ORDER BY 1,2"
    Set TblEmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblEmp.EOF) Then
        Ns = TblEmp("Codigo") + " - " + TblEmp("Fantasia")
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
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub MnuLog_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContLog.Show
End Sub
'******************************************************************************************
Private Sub MnuLiberar_Click()
    MsgSair = MsgBox("Tem certerza que não existe outro usuário" + Chr(13) + "Lançando ou fazendo Carga ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    If MsgSair = vbYes Then
        SQL = "DROP TABLE " + UsuarioOracle + ".CargaContabil"
        AbreTabela.SqlSELECT (SQL)
        SQL = "DROP TABLE " + UsuarioOracle + ".LancamentoContabil"
        AbreTabela.SqlSELECT (SQL)
        MsgBox "LIBERADO COM SUCESSO !!!", vbInformation, "Atenção"
    End If
End Sub
'******************************************************************************************
Sub Picture1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = MDIForm1.Caption
    StatusBar1.Panels(1).Picture = Image1.Picture
    StatusBar1.Panels(2).Picture = Image2.Picture
End Sub
Private Sub MDIForm_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = MDIForm1.Caption
    StatusBar1.Panels(1).Picture = Image1.Picture
    StatusBar1.Panels(2).Picture = Image2.Picture
End Sub
Private Sub MDIForm_Resize()
    CmdSair.Left = MDIForm1.Width - 700
End Sub
Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Ativar = "Sair" Then
        MsgSair = MsgBox("Deseja realmente abandonar a aplicação ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
        If MsgSair = vbYes Then
            Cancel = False
        Else
            Cancel = True
        End If
    End If
End Sub
'********************************************************************************************************************************
'************************************************* CHAMADAS DE PROGRAMAS ********************************************************
'******************************************************** PADRAO ****************************************************************
'********************************************************************************************************************************
Private Sub CmdWorkEmp_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Data e Empresa de Serviço"
    StatusBar1.Panels(1).Picture = CmdWorkEmp.Picture
End Sub
Private Sub CmdWorkEmp_Click()
    FrmMnuWorkEmp.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuSobre_Click()
    FrmSobre.Show
End Sub
Private Sub MunNoVersao_Click()
    FrmNoVersao.Show
End Sub
Private Sub CmdSobre_Click()
    FrmSobre.Show
End Sub
Private Sub CmdSobre_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Informações Sobre o Sistema"
    StatusBar1.Panels(1).Picture = CmdSobre.Picture
End Sub
Private Sub MnuSair_Click()
    Ativar = "Sair"
    Unload Me
End Sub
Private Sub CmdSair_Click()
    Ativar = "Sair"
    Unload Me
End Sub
Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Abandonar o Sistema"
    StatusBar1.Panels(1).Picture = CmdSair.Picture
End Sub
'********************************************************************************************************************************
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
'********************************************************************************************************************************
'******************************************************** CADASTRO **************************************************************
'********************************************************************************************************************************
Private Sub MnuCadBanco_Click()
    FrmCadBanco.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCadCCusto_Click()
    FrmCadCCusto.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCadGrupo_Click()
    FrmCadCCustoGrupo.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCadMunicipios_Click()
    FrmCadMunicipio.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCepPadrao_Click()
    FrmCepPadrao.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCep_Click()
    FrmCep.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCadEmpresa_Click()
    FrmCadEmpresa.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuLivCadEmpresa_Click()
    FrmLivCadEmpresa.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuVincEmpresa_Click()
    FrmVinculoEmpresa.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCadastroContabilista_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmCadContabilista.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCadCliente_Click()
    FrmCadCliente.Show
End Sub
Private Sub MnuContabilista_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContContabilista.Show
End Sub
Private Sub MnuCadFornecedor_Click()
    FrmCadFornecedor.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContNatureza_Click()
    FrmContNatureza.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSigla_Click()
    FrmContSigla.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCadTipoMovimento_Click()
    FrmCadTipoMovimento.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCadTipoMovimentoGr_Click()
    FrmCadTipoMovimentoGr.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdContPlano_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContPlano.Show
End Sub
Private Sub CmdContPlano_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de Plano de Contas"
    StatusBar1.Panels(1).Picture = CmdContPlano.Picture
End Sub
Private Sub MnuContPlano_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContPlano.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedEcfSocioEmp_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedEcfSocioEmp.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedEcfY671_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedEcfY671.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedEcfY672_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedEcfY672.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedPlano_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedPlano.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedEcfPlano_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedEcfPlano.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContXls_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContXls.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamica_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamica.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaIR_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaIR.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPJ_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaPJ.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPres_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaPres.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPrIr_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaPrIr.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPrCs_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaPrCs.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPrCsll_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaPrCsll.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaLalurIR_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaLalurIR.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaLacsIR_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaLacsIR.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaN500_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaN500.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaN620_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaN620.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaN660_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaN660.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaN670_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSpedTabDinamicaN670.Show
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub MnuContSpedEcfN500_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedEcfN500.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedEcfN620_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedEcfN620.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedEcfN660_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedEcfN660.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedEcfN670_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedEcfN670.Show
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub MnuContSpedEcfPlanoVinc_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedEcfPlanoVinc.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaVinc_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedTabDinamicaVinc.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaIRVinc_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedTabDinamicaIRVinc.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPJVinc_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedTabDinamicaPJVinc.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPresVinc_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedTabDinamicaPresVinc.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPrIrVinc_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedTabDinamicaPrIrVinc.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPrCsVinc_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedTabDinamicaPrCsVinc.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSpedTabDinamicaPrCsllVinc_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContSpedTabDinamicaPrCsllVinc.Show
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub MnuContPlanoVincLalurLacs_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContPlanoVincLalurLacs.Show
End Sub
'********************************************************************************************************************************
Private Sub CadastrodeParametros_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmCadParametros.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContApuracao_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContApuracao.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContForCliGrupo_Click()
    FrmContForCliGrupo.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContDocApres_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContApuracao.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContEstFiscal_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContEstFiscal.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContFolha_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContFolha.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContFolhaEmpresa_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContFolhaEmpresa.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContCaf_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContCaf.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContPisCofins_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContPisCofins.Show
End Sub
Private Sub MnuContI157_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContI157.Show

End Sub


'********************************************************************************************************************************
Private Sub MnuContRateio_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContRateio.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContSetor_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContSetor.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContHistorico_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContHistorico.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuFinTipoJurDesc_Click()
    FrmFinTipoJurDesc.Show
End Sub
'********************************************************************************************************************************
'******************************************************** CONSULTA **************************************************************
'********************************************************************************************************************************
Private Sub MnuContBI_Click()
    FrmContBI.Show
End Sub
Private Sub CmdContBI_Click()
    FrmContBI.Show
End Sub
Private Sub FrmContBI_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona BI-Consulta Business Intelligence"
    StatusBar1.Panels(1).Picture = CmdContBI.Picture
End Sub
'********************************************************************************************************************************
'********************************************************** CUSTOS **************************************************************
'********************************************************************************************************************************
Private Sub MnuContCusBI_Click()
    FrmContCusBI.Show
End Sub

'********************************************************************************************************************************
Private Sub MnuContCusCriterio_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContCusCriterio.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContCusGrupo_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContCusGrupo.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContCusRateio_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContCusRateio.Show
End Sub

'********************************************************************************************************************************
Private Sub MnuContCusTipoMovimento_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    FrmContCusTipoMovimento.Show
End Sub
'********************************************************************************************************************************
'*********************************************************** LANÇAMENTOS ********************************************************
'********************************************************************************************************************************
Private Sub CmdContLancamento_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************

    vEmpRetorno = ""
    If VerificaAssociacaoEmpresa(TblWorkEmp("Empresa")) = False Then
        MsgBox " Empresa " + TblWorkEmp("Empresa") + " selecionada," _
            + " associada a Empresa Contábil " + vEmpRetorno + ". Importação não autorizada!" _
            + Chr(13) + " Efetue importação de Lançamentos Contábeis pela Empresa " + vEmpRetorno + " na qual a Empresa " + TblWorkEmp("Empresa") + " está associada!", vbCritical, "Atenção"
            vEmpRetorno = ""
        Exit Sub
    End If

    If TabelaExiste(UsuarioOracle + ".CargaContabil") Then
        MsgBox "Módulo de Carga em uso por outro usuário...", vbExclamation, "Atenção"
        Exit Sub
    End If
    If Not (TabelaExiste(UsuarioOracle + ".LancamentoContabil")) Then
        SQL = "CREATE TABLE " + UsuarioOracle + ".LancamentoContabil AS SELECT 'USO' AS USO FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    End If
    On Error Resume Next
    FrmContLancamento.Show
End Sub
Private Sub CmdContLancamento_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de Lançamentos Contábeis"
    StatusBar1.Panels(1).Picture = CmdContLancamento.Picture
End Sub
Private Sub MnuContLancamento_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    vEmpRetorno = ""
    If VerificaAssociacaoEmpresa(TblWorkEmp("Empresa")) = False Then
        MsgBox " Empresa " + TblWorkEmp("Empresa") + " selecionada," _
            + " associada a Empresa Contábil " + vEmpRetorno + ". Importação não autorizada!" _
            + Chr(13) + " Efetue importação de Lançamentos Contábeis pela Empresa " + vEmpRetorno + " na qual a Empresa " + TblWorkEmp("Empresa") + " está associada!", vbCritical, "Atenção"
            vEmpRetorno = ""
        Exit Sub
    End If

    If TabelaExiste("" + UsuarioOracle + ".CargaContabil") Then
        MsgBox "Módulo de Carga em uso por outro usuário...", vbExclamation, "Atenção"
        Exit Sub
    End If

    If Not (TabelaExiste("" + UsuarioOracle + ".LancamentoContabil")) Then
        SQL = "CREATE TABLE " + UsuarioOracle + ".LancamentoContabil AS SELECT 'USO' AS USO FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    End If
    On Error Resume Next
    FrmContLancamento.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContExclusaoLct_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContExclusaoLct.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContExclusao_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    On Error Resume Next
    FrmContExclusao.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdContImportacaoApuCC_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContImportacaoApuCC.Show
End Sub
Private Sub CmdContImportacaoApuCC_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Fechamento Mensal - Apuração de Resultado (ccusto)"
    StatusBar1.Panels(1).Picture = CmdContImportacaoApu.Picture
End Sub
Private Sub MnuContImportacaoApuCC_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContImportacaoApuCC.Show
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdContImportacaoApu_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContImportacaoApu.Show
End Sub
Private Sub CmdContImportacaoApu_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Fechamento Mensal - Apuração de Resultado (Geral)"
    StatusBar1.Panels(1).Picture = CmdContImportacaoApu.Picture
End Sub
Private Sub MnuContImportacaoApu_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContImportacaoApu.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContRateioLanc_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContRateioLanc.Show
End Sub
'********************************************************************************************************************************
'********************************************************* OPERACIONAIS *********************************************************
'********************************************************************************************************************************
Private Sub MnuContAjuste_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    If TabelaExiste("VI_SL_SUPERUS") Then
        '************************************************************************************************************************
        SQL = "SELECT * From ContFechaSuperus" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYYYY")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Período Contábil Encerrado {Bloqueado}" & Chr(13) & "Ajuste de Saldo não Autorizado.", vbInformation, "Mensagem..."
            Set TblCons = Nothing
            Exit Sub
        End If
        '************************************************************************************************************************
    End If
    Transfer = "MENU"
    FrmContAjuste.Show
End Sub
Private Sub CmdContAjuste_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    If TabelaExiste("VI_SL_SUPERUS") Then
        '************************************************************************************************************************
        SQL = "SELECT * From ContFechaSuperus" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYYYY")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Período Contábil Encerrado {Bloqueado}" & Chr(13) & "Ajuste de Saldo não Autorizado.", vbInformation, "Mensagem..."
            Set TblCons = Nothing
            Exit Sub
        End If
        '************************************************************************************************************************
    End If
    FrmContAjuste.Show
End Sub
Private Sub CmdContAjuste_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona as Ajuste de Saldos de Lançamentos Contábeis"
    StatusBar1.Panels(1).Picture = CmdContAjuste.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuContRazaoCsv_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContRazaoCsv.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContDiarioMag_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContDiarioMag.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContIn11683_Click()
    MsgBox "Somente para empresa Sociedade Anonima", vbExclamation, "Atenção"
End Sub
'********************************************************************************************************************************
Private Sub MnuContLayOutSRF068_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContLayOutSRF068.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContLayOutINSS_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContLayOutInss.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContFCont_Click()
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
   On Error Resume Next
   FrmContFCont.Show
End Sub
Private Sub CmdContFCont_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
   On Error Resume Next
   FrmContFCont.Show
End Sub
Private Sub CmdContFCont_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do FCont Contábil"
   StatusBar1.Panels(1).Picture = CmdContFCont.Picture
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub MnuContSpedEcf_Click()
   On Error Resume Next
   If CDate(TblWorkEmp("Data")) <= CDate("31/12/2014") Then FrmContSpedEcf.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2015") Then FrmContSpedEcf2015.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2016") Then FrmContSpedEcf2016.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2017") Then FrmContSpedEcf2017.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2018") Then FrmContSpedEcf2018.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2019") Then FrmContSpedEcf2019.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2020") Then FrmContSpedEcf2020.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2021") Then FrmContSpedEcf2021.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2022") Then FrmContSpedEcf2022.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2023") Then FrmContSpedEcf2023.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2024") Then FrmContSpedEcf2024.Show: Exit Sub
   MsgBox "Selecione data menor ou igual a 31/12/2024", , "Atençao !!!"
End Sub
Private Sub CmdContSpedEcf_Click()
   On Error Resume Next
   If CDate(TblWorkEmp("Data")) <= CDate("31/12/2014") Then FrmContSpedEcf.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2015") Then FrmContSpedEcf2015.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2016") Then FrmContSpedEcf2016.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2017") Then FrmContSpedEcf2017.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2018") Then FrmContSpedEcf2018.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2019") Then FrmContSpedEcf2019.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2020") Then FrmContSpedEcf2020.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2021") Then FrmContSpedEcf2021.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2022") Then FrmContSpedEcf2022.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2023") Then FrmContSpedEcf2023.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2024") Then FrmContSpedEcf2024.Show: Exit Sub
   MsgBox "Selecione data menor ou igual a 31/12/2024", , "Atençao !!!"
End Sub
Private Sub CmdContSpedEcf_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do Sped Ecf"
   StatusBar1.Panels(1).Picture = CmdContSpedEcf.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuContSped_Click()
   If CDate(TblWorkEmp("Data")) <= CDate("31/12/2012") Then FrmContSped.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2013") Then FrmContSped2013.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2014") Then FrmContSped2014.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2015") Then FrmContSped2015.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2016") Then FrmContSped2016.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2017") Then FrmContSped2017.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2018") Then FrmContSped2018.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2019") Then FrmContSped2019.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2020") Then FrmContSped2020.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2021") Then FrmContSped2021.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2022") Then FrmContSped2022.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2023") Then FrmContSped2023.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2024") Then FrmContSped2024.Show: Exit Sub
   MsgBox "Selecione data menor ou igual a 31/12/2024", , "Atençao !!!"
End Sub
Private Sub CmdContSped_Click()
   On Error Resume Next
   If CDate(TblWorkEmp("Data")) <= CDate("31/12/2012") Then FrmContSped.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2013") Then FrmContSped2013.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2014") Then FrmContSped2014.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2015") Then FrmContSped2015.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2016") Then FrmContSped2016.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2017") Then FrmContSped2017.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2018") Then FrmContSped2018.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2019") Then FrmContSped2019.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2020") Then FrmContSped2020.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2021") Then FrmContSped2021.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2022") Then FrmContSped2022.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2023") Then FrmContSped2023.Show: Exit Sub
   If Format(TblWorkEmp("Data"), "YYYY") = CDate("2024") Then FrmContSped2024.Show: Exit Sub
   MsgBox "Selecione data menor ou igual a 31/12/2024", , "Atençao !!!"
End Sub
Private Sub CmdContSped_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do Sped Contábil"
   StatusBar1.Panels(1).Picture = CmdContSped.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuAuditorContabil_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
   On Error Resume Next
   FrmContAuditorContabil.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContEfetivacao_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContEfetivacao.Show
End Sub
Private Sub CmdContEfetivacao_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContEfetivacao.Show
End Sub
Private Sub CmdContEfetivacao_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona o Bloqueio-Efetivação dos Lançamentos"
    StatusBar1.Panels(1).Picture = CmdContEfetivacao.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuContImportacao_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    vEmpRetorno = ""
    If VerificaAssociacaoEmpresa(TblWorkEmp("Empresa")) = False Then
        MsgBox " Empresa " + TblWorkEmp("Empresa") + " selecionada," _
            + " associada a Empresa Contábil " + vEmpRetorno + ". Importação não autorizada!" _
            + Chr(13) + " Efetue importação de Lançamentos Contábeis pela Empresa " + vEmpRetorno + " na qual a Empresa " + TblWorkEmp("Empresa") + " está associada!", vbCritical, "Atenção"
            vEmpRetorno = ""
        Exit Sub
    End If

    If TabelaExiste("" + UsuarioOracle + ".CargaContabil") Then
        MsgBox "Módulo de Carga em uso por outro usuário...", vbExclamation, "Atenção"
        Exit Sub
    End If

    If TabelaExiste("" + UsuarioOracle + ".LancamentoContabil") Then
        MsgBox "Módulo de lançamento em uso por outro usuário...", vbExclamation, "Atenção"
        Exit Sub
    End If

    SQL = "CREATE TABLE " + UsuarioOracle + ".CargaContabil AS SELECT 'USO' AS USO FROM DUAL"
    AbreTabela.SqlSELECT (SQL)
    On Error Resume Next
    FrmContOperRxSuperus.Show
End Sub
Private Sub CmdContImportacao_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    vEmpRetorno = ""
    If VerificaAssociacaoEmpresa(TblWorkEmp("Empresa")) = False Then
        MsgBox " Empresa " + TblWorkEmp("Empresa") + " selecionada," _
            + " associada a Empresa Contábil " + vEmpRetorno + ". Importação não autorizada!" _
            + Chr(13) + " Efetue importação de Lançamentos Contábeis pela Empresa " + vEmpRetorno + " na qual a Empresa " + TblWorkEmp("Empresa") + " está associada!", vbCritical, "Atenção"
            vEmpRetorno = ""
        Exit Sub
    End If

    If TabelaExiste("" + UsuarioOracle + ".CargaContabil") Then
        MsgBox "Módulo de Carga em uso por outro usuário...", vbExclamation, "Atenção"
        Exit Sub
    End If

    If TabelaExiste("" + UsuarioOracle + ".LancamentoContabil") Then
        MsgBox "Módulo de lançamento em uso por outro usuário...", vbExclamation, "Atenção"
        Exit Sub
    End If

    SQL = "DROP TABLE " + UsuarioOracle + ".CargaContabil"
    AbreTabela.SqlSELECT (SQL)
    

    SQL = "CREATE TABLE " + UsuarioOracle + ".CargaContabil AS SELECT 'USO' AS USO FROM DUAL"
    AbreTabela.SqlSELECT (SQL)
    On Error Resume Next
    FrmContOperRxSuperus.Show
End Sub
Private Sub CmdContImportacao_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona as Importações de Lançamentos Contábeis"
    StatusBar1.Panels(1).Picture = CmdContImportacao.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuContSosNum_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    On Error Resume Next
    FrmContSosNum.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContFinNovamente_Click()
    FrmContImportacao.Show
    MsgSair = MsgBox("Deseja liberar os Lançamentos de abandonar a aplicação ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    If MsgSair = vbYes Then
        Cancel = False
    Else
        Cancel = True
    End If
End Sub
'********************************************************************************************************************************
Private Sub MnuContTravamento_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContTravamento.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContTrocaClass_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContTrocaClass.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContOperTxRxGrupo_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContTxRxGrupo.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContOperTxSuperus_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContOperTxSuperus.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContOperRxSuperus_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    vEmpRetorno = ""
    If VerificaAssociacaoEmpresa(TblWorkEmp("Empresa")) = False Then
        MsgBox " Empresa " + TblWorkEmp("Empresa") + " selecionada," _
            + " associada a Empresa Contábil " + vEmpRetorno + ". Importação não autorizada!" _
            + Chr(13) + " Efetue importação de Lançamentos Contábeis pela Empresa " + vEmpRetorno + " na qual a Empresa " + TblWorkEmp("Empresa") + " está associada!", vbCritical, "Atenção"
        vEmpRetorno = ""
        Exit Sub
    End If
    FrmContOperRxSuperus.Show
End Sub
'*************************************************************************************
Private Sub MnuVerificaQuery_Click()
    FrmVerificaQueryContabil.Show
End Sub
'********************************************************************************************************************************
'******************************************************** RELATÓRIOS ************************************************************
'********************************************************************************************************************************
Private Sub MnuContAbrirDRE_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContAbreDRE.Show
End Sub
Private Sub MnuContBloqueio_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContBloqueio.Show
End Sub
Private Sub MnuContBalancete_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContBalancete.Show
End Sub
Private Sub CmdContBalancete_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContBalancete.Show
End Sub
Private Sub CmdContBalancete_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Balanços e Balancetes Contábeis"
    StatusBar1.Panels(1).Picture = CmdContBalancete.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuContCmv_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContCmv.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContDctf_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContDctf.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContDemonstrativo_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContDemonstrativo.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContEconomico_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContEconomico.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContDiario_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContDiario.Show
End Sub
Private Sub CmdContDiario_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContDiario.Show
End Sub
Private Sub CmdContDiario_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Diários Contábeis"
    StatusBar1.Panels(1).Picture = CmdContDiario.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuContDlpa_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContDlpa.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContDmpl_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContDmpl.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContLalur_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContLalur.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContLacs_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContLacs.Show
End Sub
Private Sub MnuContIrCsll_Click()
    FrmContIrCsll.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContLalurCfg_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContLalurCfg.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContFaturamentoRel_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContFaturamentoRel.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuRelLivFatComp_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
  FrmLivRelFatComp.Show
End Sub
'*************************************************************************************
Private Sub MnuContLancamentoRel_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContLancamentoRel.Show
End Sub
Private Sub CmdContLancamentoRel_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContLancamentoRel.Show
End Sub
Private Sub CmdContLancamentoRel_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Relatórios do Cadastro de Lançamentos Contábeis"
    StatusBar1.Panels(1).Picture = CmdContLancamentoRel.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuContPlanoRel_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContPlanoRel.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContRazao_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContRazao.Show
End Sub
Private Sub CmdContRazao_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContRazao.Show
End Sub
Private Sub CmdContRazao_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Razões Contábeis"
    StatusBar1.Panels(1).Picture = CmdContRazao.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuContTermo_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContTermo.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuContCtsForn_Click()
    '****************************************************************************************************************************
    If Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade") <> TblWorkEmp("Empresa") Then
       MsgBox "Selecione Empresa Cabeça : " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"), vbInformation, "Atenção"
       Exit Sub
    End If
    '****************************************************************************************************************************
    FrmContCtsForn.Show
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub Timer1_Timer()
    Exit Sub
    If CmdContAjuste.Picture = ImgOk Then Exit Sub
    If CmdContAjuste.Picture = Img Then CmdContAjuste.Picture = ImgNao: Exit Sub
    If CmdContAjuste.Picture = ImgNao Then CmdContAjuste.Picture = Img: Exit Sub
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
    ServerOk = ""
    '*****************************************************************************************************************************
    On Error GoTo 1000
    Arquivo.Close
    Set Arquivo = Nothing1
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



