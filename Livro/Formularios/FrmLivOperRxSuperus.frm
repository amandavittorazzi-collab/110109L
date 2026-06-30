VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivOperRxSuperus 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importações de Lançamentos Fiscais-Superus"
   ClientHeight    =   6405
   ClientLeft      =   4290
   ClientTop       =   3030
   ClientWidth     =   11610
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivOperRxSuperus.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11610
   Visible         =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   6500
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11535
      _Version        =   65536
      _ExtentX        =   20346
      _ExtentY        =   11465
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
      Begin VB.Frame FraBlock 
         Height          =   6840
         Left            =   10920
         TabIndex        =   33
         Top             =   -2940
         Width           =   11700
         Begin VB.CommandButton CmdBlqSair 
            Caption         =   "&Sair"
            Height          =   800
            Left            =   6105
            Picture         =   "FrmLivOperRxSuperus.frx":030A
            Style           =   1  'Graphical
            TabIndex        =   38
            Top             =   4680
            Width           =   5000
         End
         Begin VB.CommandButton CmdBlq 
            Caption         =   "&Liberação Técnica"
            Height          =   800
            Left            =   300
            Picture         =   "FrmLivOperRxSuperus.frx":0614
            Style           =   1  'Graphical
            TabIndex        =   37
            Top             =   4680
            Width           =   5000
         End
         Begin VB.ListBox ListaBlq 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1380
            Left            =   1440
            TabIndex        =   36
            Top             =   2550
            Width           =   7750
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Verifique se realmente os Usuários da Lista está fazendo as importações , caso contrario faça liberação técnica"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   975
            Left            =   690
            TabIndex        =   34
            Top             =   630
            Width           =   9795
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            Caption         =   "Esta sendo Bloqueado pelo Usuário"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   285
            Left            =   1440
            TabIndex        =   35
            Top             =   2250
            Width           =   7755
         End
      End
      Begin VB.CommandButton CmdLiberar 
         Appearance      =   0  'Flat
         Caption         =   "&Liberação Técnica"
         Height          =   700
         Left            =   6900
         Picture         =   "FrmLivOperRxSuperus.frx":0EDE
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   5550
         Width           =   2200
      End
      Begin VB.CommandButton CmdExcluir 
         Appearance      =   0  'Flat
         Caption         =   "&Excluir"
         Enabled         =   0   'False
         Height          =   700
         Left            =   2400
         Picture         =   "FrmLivOperRxSuperus.frx":17A8
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   5550
         Width           =   2200
      End
      Begin VB.CommandButton CmdOK 
         Appearance      =   0  'Flat
         Caption         =   "&Importar"
         Enabled         =   0   'False
         Height          =   700
         Left            =   4650
         Picture         =   "FrmLivOperRxSuperus.frx":2072
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   5550
         Width           =   2200
      End
      Begin VBUProgressBarControl.VBUProgress TermometroII 
         Height          =   150
         Left            =   150
         Top             =   6240
         Visible         =   0   'False
         Width           =   11250
         _ExtentX        =   19844
         _ExtentY        =   265
         BackColor       =   12640511
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   33023
         Picture         =   "FrmLivOperRxSuperus.frx":293C
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.CheckBox ChkTodosCadastrais 
         Caption         =   "Check1"
         Height          =   225
         Left            =   7500
         TabIndex        =   44
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   240
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Frame FraEmpresa 
         Height          =   4035
         Left            =   4560
         TabIndex        =   29
         Top             =   120
         Width           =   2900
         Begin VB.ListBox ListaEmpresa 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3630
            Left            =   30
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   31
            Top             =   380
            Width           =   2800
         End
         Begin VB.CheckBox ChkTodos 
            Caption         =   "Check1"
            Height          =   225
            Left            =   70
            TabIndex        =   30
            ToolTipText     =   "Marcar e Desmarcar Todos"
            Top             =   130
            Width           =   255
         End
         Begin VB.Label LblEmpresa 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   30
            TabIndex        =   32
            Top             =   130
            Width           =   2805
         End
      End
      Begin VB.ListBox ListaCadastral 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3660
         Left            =   7455
         Style           =   1  'Checkbox
         TabIndex        =   23
         Top             =   480
         Visible         =   0   'False
         Width           =   3900
      End
      Begin VB.CommandButton CmdCadastrais 
         Appearance      =   0  'Flat
         Caption         =   "&Importar Dados Cadastrais"
         Enabled         =   0   'False
         Height          =   700
         Left            =   150
         Picture         =   "FrmLivOperRxSuperus.frx":2958
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   5550
         Width           =   2200
      End
      Begin VB.CommandButton CmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "&Sair"
         Height          =   700
         Left            =   9160
         Picture         =   "FrmLivOperRxSuperus.frx":2C62
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   5550
         Width           =   2200
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4425
         Left            =   150
         TabIndex        =   1
         Top             =   150
         Width           =   4320
         _Version        =   65536
         _ExtentX        =   7620
         _ExtentY        =   7805
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.Frame FraRegistro 
            BorderStyle     =   0  'None
            Height          =   2145
            Left            =   150
            TabIndex        =   39
            Top             =   2250
            Visible         =   0   'False
            Width           =   4035
            Begin VB.ListBox ListaChave 
               Height          =   1110
               Left            =   2220
               Sorted          =   -1  'True
               TabIndex        =   43
               ToolTipText     =   "DuploClick para Excluir"
               Top             =   870
               Width           =   1665
            End
            Begin VB.CheckBox ChkRegistro 
               Caption         =   "Carregar algumas Chaves Registro"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00008000&
               Height          =   315
               Left            =   150
               TabIndex        =   41
               Top             =   0
               Width           =   3750
            End
            Begin VB.TextBox TxtChave 
               Alignment       =   2  'Center
               Height          =   345
               Left            =   2220
               TabIndex        =   40
               Top             =   480
               Width           =   1665
            End
            Begin VB.Image Image1 
               BorderStyle     =   1  'Fixed Single
               Height          =   885
               Left            =   60
               Picture         =   "FrmLivOperRxSuperus.frx":2F6C
               Stretch         =   -1  'True
               Top             =   990
               Width           =   1995
            End
            Begin VB.Label Label3 
               Caption         =   "Informe a Chave Registro :"
               Height          =   315
               Left            =   200
               TabIndex        =   42
               Top             =   480
               Width           =   1950
            End
         End
         Begin VB.Frame FraCarga 
            BorderStyle     =   0  'None
            Height          =   2265
            Left            =   150
            TabIndex        =   2
            Top             =   100
            Width           =   4035
            Begin VB.CheckBox ChkCadastral 
               Caption         =   "Importar Dados Cadastrais"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   150
               TabIndex        =   24
               Top             =   1680
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "06 - Inventário (Estoque) (LIVESTINV)"
               Enabled         =   0   'False
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   6
               Left            =   150
               TabIndex        =   8
               Top             =   1230
               Visible         =   0   'False
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "05 - Cartões (Débito/Crédito) (CCC)"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   5
               Left            =   150
               TabIndex        =   7
               Top             =   1020
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "04 - Outras Entradas/Saidas (MIP)"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   4
               Left            =   150
               TabIndex        =   6
               Top             =   810
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "03 - Vendas e Faturamento   (ECFs) "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   3
               Left            =   150
               TabIndex        =   5
               Top             =   600
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "02 - Vendas e Faturamento   (PEDIDOS)"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   2
               Left            =   150
               TabIndex        =   4
               Top             =   390
               Width           =   3800
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "01 - Compras e Entradas Diversas  (GEMS)  "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   1
               Left            =   150
               TabIndex        =   3
               Top             =   180
               Width           =   3800
            End
            Begin VB.CheckBox ChkLimpar 
               Caption         =   "Limpar e Carregar Novamente os Dados"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   255
               Left            =   150
               TabIndex        =   9
               Top             =   1440
               Value           =   1  'Checked
               Width           =   3800
            End
         End
         Begin VB.Image Image4 
            BorderStyle     =   1  'Fixed Single
            Height          =   1515
            Left            =   150
            Picture         =   "FrmLivOperRxSuperus.frx":14602
            Stretch         =   -1  'True
            Top             =   210
            Width           =   4020
         End
         Begin VB.Label LblMens 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   225
            Left            =   2070
            TabIndex        =   20
            Top             =   3570
            Visible         =   0   'False
            Width           =   135
         End
      End
      Begin VB.Frame FraData 
         ForeColor       =   &H000000C0&
         Height          =   900
         Left            =   150
         TabIndex        =   10
         Top             =   4500
         Width           =   11250
         Begin VB.TextBox TxtDataIni 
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
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   8400
            MaxLength       =   10
            TabIndex        =   12
            Top             =   350
            Width           =   1150
         End
         Begin VB.TextBox TxtDataFin 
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
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   9750
            MaxLength       =   10
            TabIndex        =   14
            Top             =   350
            Width           =   1150
         End
         Begin VB.Label LblMsnEmp 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   120
            TabIndex        =   28
            Top             =   180
            Width           =   7100
         End
         Begin VB.Label LblMsn 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Importações de Lançamentos Fiscais-Superus"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   120
            TabIndex        =   21
            Top             =   510
            Width           =   7095
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   7650
            TabIndex        =   11
            Top             =   400
            Width           =   465
         End
         Begin VB.Label LblDataA 
            AutoSize        =   -1  'True
            Caption         =   "à"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   9600
            TabIndex        =   13
            Top             =   400
            Width           =   90
         End
      End
      Begin Threed.SSCheck ChkFk 
         Height          =   285
         Left            =   4560
         TabIndex        =   45
         Top             =   4230
         Width           =   2505
         _Version        =   65536
         _ExtentX        =   4419
         _ExtentY        =   503
         _StockProps     =   78
         Caption         =   "Analisar Cst(s)"
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   150
         Left            =   150
         Top             =   5400
         Width           =   11250
         _ExtentX        =   19844
         _ExtentY        =   265
         BackColor       =   12648384
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   32768
         Picture         =   "FrmLivOperRxSuperus.frx":1CE2E
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.Label LblDispMns 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   7455
         TabIndex        =   46
         Top             =   4230
         Visible         =   0   'False
         Width           =   3900
      End
      Begin VB.Label LblDadosCadastrais 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "DADOS CADASTRAIS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   7440
         TabIndex        =   22
         Top             =   240
         Visible         =   0   'False
         Width           =   3900
      End
   End
   Begin VB.Frame FraDenuncia 
      Height          =   645
      Left            =   360
      TabIndex        =   25
      Top             =   2280
      Visible         =   0   'False
      Width           =   4035
      Begin VB.OptionButton OpIncluirDenuncia 
         Caption         =   "Incluir Dados da Denuncia"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   210
         Left            =   150
         MaskColor       =   &H00FF0000&
         TabIndex        =   27
         Top             =   380
         Width           =   3495
      End
      Begin VB.OptionButton OpSomenteDenuncia 
         Caption         =   "Somente Dados da Denuncia"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   210
         Left            =   150
         MaskColor       =   &H00FF0000&
         TabIndex        =   26
         Top             =   140
         Width           =   3735
      End
   End
End
Attribute VB_Name = "FrmLivOperRxSuperus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim EmpresaBase As String
Dim EmpresaTxtChave As String
Dim EmpresaOrigem As Integer
Dim ChkCadastrais As Boolean
Dim TblConsProd As Recordset
Dim RegimeApuracao As Integer
Dim BlqChave(9999) As String
Dim Mensagem As String
Dim ImportacaoCancelada As Boolean
Dim RegApur As String
Dim SimplesCst090 As String
Dim ImportacaoOk As Boolean
Dim IntegracaoSuperus As Boolean
Dim GerarEstoqueFiscal As String
'********************************************************************************************************************************
Dim Gare                As String
Dim GareAutenticacao    As String
Dim GareCodReceita      As String
Dim GareData            As Date
Dim GareNaoCalc         As String
Dim GareObservacao      As String
Dim GarePagamento       As Date
Dim GareReferencia      As String
Dim GareValor           As Double
Dim Gnre                As String
Dim GnreAutenticacao    As String
Dim GnreCodReceita      As String
Dim GnreData            As Date
Dim GnreNaoCalc         As String
Dim GnreObservacao      As String
Dim GnrePagamento       As Date
Dim GnreReferencia      As String
Dim GnreValor           As Double
Dim GuiaFcp             As String
Dim GuiaFcpAutenticacao As String
Dim GuiaFcpCodReceita   As String
Dim GuiaFcpData         As Date
Dim GuiaFcpNaoCalc      As String
Dim GuiaFcpObservacao   As String
Dim GuiaFcpPagamento    As Date
Dim GuiaFcpReferencia   As String
Dim GuiaFcpSt           As String
Dim GuiaFcpStData       As Date
Dim GuiaFcpValor        As Double
'********************************************************************************************************************************
Dim ClickOk             As Boolean
'********************************************************************************************************************************
Dim TblConsViEntradas      As Recordset
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Dim VerEstProc As Integer
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    DataIni = MDataPri(TblWorkEmp("Data"))
    DataFin = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    TxtDataIni = DataIni
    TxtDataFin = DataFin
    '****************************************************************************************************************************
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        TabelaDestinatario = "CadDestinatario"
    Else
        TabelaDestinatario = "CadCliente"
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    FraBlock.Left = 0
    FraBlock.Top = 0
    FraBlock.Visible = False
    '****************************************************************************************************************************
    FraRegistro.Height = 350
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT RegApur,SimplesCst090,GerarEstoqueFiscal FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    RegApur = MNull(TblCons("RegApur"))
    SimplesCst090 = MNull(TblCons("SimplesCst090"))
    GerarEstoqueFiscal = MNull(TblCons("GerarEstoqueFiscal"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT IntegracaoSuperus,IntegracaoSuperusContabil,LogContabil,LogLivro FROM CadEmpresaIntegracao" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    IntegracaoSuperus = MNull(TblCons("IntegracaoSuperus")) = "X"
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <> '00'" + Chr(13)
    'vai tirar para todos os clientes essa empresa 51 ?
    'SQL = SQL + " AND   Codigo <> '51'" + Chr(13) 'Darlan pediu para tirar - pocesso mandou colocarProcesso#00260860 — Empresa 51 - Mica Mialich
    
    
    
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    EmpresaOrigem = 0
    EmpresaOrigem = VinculoEmpresa(TblWorkEmp("Empresa"), "Origem")
    If EmpresaOrigem = 0 Then
        Me.Hide
        MsgBox "Empresa não vinculada no cadastro de empresa, favor verificar. !!!", vbExclamation, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    ListaCadastral.Clear
    ListaCadastral.AddItem ("01-CARTÕES DEB/CRED")
    ListaCadastral.AddItem ("02-CEPS ATIVOS")
    ListaCadastral.AddItem ("03-CEPS PADRÃO")
    ListaCadastral.AddItem ("04-DESTINATÁRIOS")
    ListaCadastral.AddItem ("05-EQUIPAMENTOS ECF")
    ListaCadastral.AddItem ("06-FORNECEDORES")
    ListaCadastral.AddItem ("07-OPERADORAS DE CARTÃO")
    ListaCadastral.AddItem ("08-PLANILHAS DE FORMAÇÃO")
    
    ListaCadastral.AddItem ("09-PRODUTOS")
    '************************************************************************************************************************
    SQL = "SELECT ApenasTributado,NVL(RegApur,'N') AS RegApur FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    If TblConsLivEmpresa("RegApur") = "N" Then
        Me.Hide
        MsgBox "Favor informar o Regime de Apuração para esta Empresa", vbExclamation, "Atenção !!!"
        Set TblConsLivEmpresa = Nothing
        FrmLivCadEmpresa.Show
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = "SELECT RegApur FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    RegimeApuracao = TblCons("RegApur")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "DROP PUBLIC SYNONYM SuperusProdutoGrupoTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutoDepartamentoTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutoSetorTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutosAtualizaTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutosRefTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutosTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusProdutosRefSeqTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusFornecedorTmp": AbreTabela.SqlSELECT (SQL)
    SQL = "DROP PUBLIC SYNONYM SuperusDestinatarioTmp": AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE CadProduto SET" + Chr(13)
    SQL = SQL + "Referencia = 'FISCAL'||SUBSTR(Codigo,1,5)||SUBSTR(Codigo,7,1)" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (" + Chr(13)
    SQL = SQL + "                   '30000-4'," + Chr(13)
    SQL = SQL + "                   '30001-2'," + Chr(13)
    SQL = SQL + "                   '30002-0'," + Chr(13)
    SQL = SQL + "                   '30003-9'," + Chr(13)
    SQL = SQL + "                   '30004-7'," + Chr(13)
    SQL = SQL + "                   '30005-5'," + Chr(13)
    SQL = SQL + "                   '30006-3'," + Chr(13)
    SQL = SQL + "                   '30007-1'," + Chr(13)
    SQL = SQL + "                   '30008-0'," + Chr(13)
    SQL = SQL + "                   '30009-8'," + Chr(13)
    SQL = SQL + "                   '30010-1'," + Chr(13)
    SQL = SQL + "                   '30011-0'," + Chr(13)
    SQL = SQL + "                   '30012-8'," + Chr(13)
    SQL = SQL + "                   '30013-6'," + Chr(13)
    SQL = SQL + "                   '30014-4'," + Chr(13)
    SQL = SQL + "                   '30015-2'," + Chr(13)
    SQL = SQL + "                   '30016-0'," + Chr(13)
    SQL = SQL + "                   '30017-9'," + Chr(13)
    SQL = SQL + "                   '30018-7'," + Chr(13)
    SQL = SQL + "                   '30019-0'," + Chr(13)
    SQL = SQL + "                   '30019-5'," + Chr(13)
    SQL = SQL + "                   '30020-9'," + Chr(13)
    SQL = SQL + "                   '30021-7'," + Chr(13)
    SQL = SQL + "                   '30022-5'," + Chr(13)
    SQL = SQL + "                   '30023-3'," + Chr(13)
    SQL = SQL + "                   '30024-1'," + Chr(13)
    SQL = SQL + "                   '30025-0'," + Chr(13)
    SQL = SQL + "                   '30026-8'," + Chr(13)
    SQL = SQL + "                   '30027-6'," + Chr(13)
    SQL = SQL + "                   '30028-4'," + Chr(13)
    SQL = SQL + "                   '30029-9'," + Chr(13)
    SQL = SQL + "                   '30030-6'," + Chr(13)
    SQL = SQL + "                   '30031-4'," + Chr(13)
    SQL = SQL + "                   '30032-2'," + Chr(13)
    SQL = SQL + "                   '30033-0'," + Chr(13)
    SQL = SQL + "                   '30034-9'," + Chr(13)
    SQL = SQL + "                   '30035-7'," + Chr(13)
    SQL = SQL + "                   '30036-5'," + Chr(13)
    SQL = SQL + "                   '30037-3'," + Chr(13)
    SQL = SQL + "                   '30038-1'," + Chr(13)
    SQL = SQL + "                   '30039-0'," + Chr(13)
    SQL = SQL + "                   '30040-3'," + Chr(13)
    SQL = SQL + "                   '30041-1'," + Chr(13)
    SQL = SQL + "                   '30042-0'," + Chr(13)
    SQL = SQL + "                   '30043-8'," + Chr(13)
    SQL = SQL + "                   '30044-6'," + Chr(13)
    SQL = SQL + "                   '30045-4'," + Chr(13)
    SQL = SQL + "                   '30046-2'," + Chr(13)
    SQL = SQL + "                   '30047-0'," + Chr(13)
    SQL = SQL + "                   '30048-9'," + Chr(13)
    SQL = SQL + "                   '30049-7'," + Chr(13)
    SQL = SQL + "                   '30050-0'," + Chr(13)
    SQL = SQL + "                   '30051-9'," + Chr(13)
    SQL = SQL + "                   '30052-7'," + Chr(13)
    SQL = SQL + "                   '30053-5'," + Chr(13)
    SQL = SQL + "                   '30054-3'," + Chr(13)
    SQL = SQL + "                   '30055-1'," + Chr(13)
    SQL = SQL + "                   '30056-0'," + Chr(13)
    SQL = SQL + "                   '30057-8'," + Chr(13)
    SQL = SQL + "                   '30058-6'," + Chr(13)
    SQL = SQL + "                   '30059-4'," + Chr(13)
    SQL = SQL + "                   '30060-8' " + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If IntegracaoSuperus = True Then
       ChkCadastral.Value = 1
       ChkCadastral.Enabled = False
       
       ChkTipo(1).Visible = False
       ChkTipo(2).Visible = False
       ChkTipo(3).Visible = False
       ChkTipo(4).Visible = False
       ChkTipo(5).Visible = False
       ChkTipo(6).Visible = False
       
       ChkLimpar.Visible = False
       
       ChkFk.Visible = False
    End If
End Sub
Private Sub ChkTodos_Click()
    ClickOk = True
    If ChkTodos.Value = 1 Then
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = False
       Next A
    End If
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.ListIndex = -1
    ClickOk = False
End Sub
Private Sub CmdOk_Click()
    '****************************************************************************************************************************
    If PLstCount(ListaEmpresa) = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma empresa", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If BlqTest(False) = True Then
        Exit Sub
    End If
    '****************************************************************************************************************************
    Dim Chave(33000) As String
    '****************************************************************************************************************************
    ImportacaoOk = True
    '****************************************************************************************************************************
    FraCod.Enabled = False
    FraData.Enabled = False
    '****************************************************************************************************************************
    CmdCadastrais.Enabled = False
    CmdOK.Enabled = False
    CmdExcluir.Enabled = False
    CmdCancel.Enabled = False
    CmdLiberar.Enabled = False
    CmdExcluir.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Lst = ListaChave.ListCount - 1
    '****************************************************************************************************************************
    For A = 0 To Lst
        Chave(A) = Mid(ListaChave.List(A), 4)
    Next A
    '****************************************************************************************************************************
    ListaChave.Clear
    '****************************************************************************************************************************
    For A = 0 To Lst
        ListaChave.AddItem (Chave(A))
        Chave(A) = ""
    Next A
    '****************************************************************************************************************************
    ImportacaoCancelada = False
    '****************************************************************************************************************************
    For Emp = 0 To ListaEmpresa.ListCount - 1
       'vai tirar para todos os clientes essa empresa 51 ?
       'If ListaEmpresa.Selected(Emp) = True And Left(ListaEmpresa.List(Emp), 2) <> "51" Then
        If ListaEmpresa.Selected(Emp) = True Then
            EmpresaBase = Left(ListaEmpresa.List(Emp), 2)
            LblMsnEmp.Caption = ListaEmpresa.List(Emp): DoEvents
            '********************************************************************************************************************
            EmpresaOrigem = 0
            EmpresaOrigem = VinculoEmpresa(EmpresaBase, "Origem")
            If EmpresaOrigem = 0 Then
                '****************************************************************************************************************
                Screen.MousePointer = 0
                '****************************************************************************************************************
                Me.Hide
                MsgBox "Empresa não vinculada no cadastro de empresa, favor verificar. !!!", vbExclamation, "Atenção !!!"
                Unload Me
                Exit Sub
            End If
            If ChkTipo(1).Value = 1 Then Tipo = "[GEMS]"
            If ChkTipo(2).Value = 1 Then Tipo = "[VENDAS]"
            If ChkTipo(3).Value = 1 Then Tipo = "[ECFS]"
            If ChkTipo(4).Value = 1 Then Tipo = "[MIP]"
            If ChkTipo(5).Value = 1 Then Tipo = "[CCC]"
            If ChkTipo(6).Value = 1 Then Tipo = "[LIVESTINV]"
            '********************************************************************************************************************
            If ChkTipo(1).Value = 1 Then
                Gems
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(2).Value = 1 Then
                Pedidos
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(3).Value = 1 Then
                Ecfs
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(4).Value = 1 Then
                Mips
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(5).Value = 1 Then
                Cartao
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
            If ChkTipo(6).Value = 1 Then
                Inventario
                If ImportacaoCancelada = True Then
                    Screen.MousePointer = 0
                    GoTo 1000
                End If
            End If
        End If
    Next Emp
    '****************************************************************************************************************************
    If ImportacaoOk = False Then GoTo 1000
    '****************************************************************************************************************************
    LblMsn = "Importações de Lançamentos Fiscais-Superus": DoEvents
    '****************************************************************************************************************************
    Vinculo_ContLancamento (TblWorkEmp("Data"))
    '****************************************************************************************************************************
    LibUnLock
    '****************************************************************************************************************************
    LblMsnEmp = ""
    LblMsn = "Importações de Lançamentos Fiscais-Superus"
    LblMens = ""
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "Importação realizada com Sucesso !!!", vbInformation, "Atenção !!!"
    Me.Show: DoEvents
    '****************************************************************************************************************************
    GoTo 2000
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "Importação Cancelada" + Chr(13) + "Ajuste o Problema e REFAÇA !!!", vbInformation, "Atenção !!!"
    Me.Show: DoEvents
    '****************************************************************************************************************************
2000
    FraCarga.Visible = True
    FraData.Visible = True
    '****************************************************************************************************************************
    FraCod.Enabled = True
    FraData.Enabled = True
    '****************************************************************************************************************************
    CmdExcluir.Enabled = True
    CmdOK.Enabled = True
    CmdLiberar.Enabled = True
    CmdCancel.Enabled = True
    '****************************************************************************************************************************
    TxtChave = ""
    ListaChave.Clear
    '****************************************************************************************************************************
    If TxtChave.Visible = True And ListaChave.ListCount = 0 Then
        CmdOK.Enabled = False
        CmdExcluir.Enabled = False
    Else
        CmdOK.SetFocus
    End If
    '****************************************************************************************************************************
'    For A = 1 To 6: ChkTipo(A).Value = 0: Next A
'    ChkLimpar.Value = 0
'    ChkCadastral.Value = 0
'    ChkRegistro.Value = 0
'    TxtChave = ""
'    ListaChave.Clear
'    For A = 0 To ListaCadastral.ListCount - 1: ListaCadastral.Selected(A) = False: Next A
'    For A = 0 To ListaEmpresa.ListCount - 1: ListaEmpresa.Selected(A) = False: Next A
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Visible = False
    '****************************************************************************************************************************
    LblMsnEmp = ""
    LblMsn = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ChkLimpar_Click()
    ChkCadastral.Value = 0
End Sub
Private Sub ChkCadastral_Click()
    If ChkCadastral.Value = 1 Then
        ChkCadastrais = True
        For A = 1 To 6
            ChkTipo(A).Value = 0
        Next A
        ChkLimpar.Value = 0
        FraEmpresa.Visible = False
        ChkTodos.Value = 0
        ListaCadastral.Visible = True
        LblDadosCadastrais.Visible = True
        ChkTodosCadastrais.Visible = True
        CmdCadastrais.Enabled = True
        CmdOK.Enabled = False
        CmdExcluir.Enabled = False
        FraRegistro.Visible = False
        ChkCadastral.Value = 1
        LblData.Visible = False
        LblDataA.Visible = False
        TxtDataIni.Visible = False
        TxtDataFin.Visible = False
    Else
        FraEmpresa.Visible = True
        ListaCadastral.Visible = False
        LblDadosCadastrais.Visible = False
        ChkTodosCadastrais.Visible = False
        For A = 0 To ListaCadastral.ListCount - 1
           ListaCadastral.Selected(A) = False
        Next A
        ListaCadastral.ListIndex = 0
        ListaCadastral.TopIndex = 0
        CmdCadastrais.Enabled = False
        CmdOK.Enabled = False
        CmdExcluir.Enabled = False
        LblData.Visible = True
        LblDataA.Visible = True
        TxtDataIni.Visible = True
        TxtDataFin.Visible = True
    End If
    ChkCadastrais = False
End Sub
Private Sub ChkTipo_Click(Index As Integer)
    ListaCadastral.Visible = False
    LblDadosCadastrais.Visible = False
    ChkTodosCadastrais.Visible = False

    FraEmpresa.Visible = True
    For A = 0 To ListaCadastral.ListCount - 1
        ListaCadastral.Selected(A) = False
    Next A
    
    If Index = 1 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("E") + Chr(13)
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If Index = 2 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("S")
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If Index = 3 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("S")
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If Index = 4 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("M")
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If Index = 6 And ChkTipo(Index).Value = 1 Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT Loja FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 SQL = SQL + " AND   Modulo = " + MSqlStr("M")
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If Not TblCons.EOF Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa " + PFormat(TblCons("Loja"), "##") + " !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     ListaEmpresa.Selected(Emp) = False
                 End If
                 Set TblCons = Nothing
            End If
        Next Emp
    End If
    If ChkCadastrais = True Then Exit Sub
    ChkCadastral.Value = 0
    TestaChk
End Sub
Private Sub TestaChk()
    B = 0
    CmdOK.Enabled = False
    CmdExcluir.Enabled = False
    For A = 1 To 6
        If ChkTipo(A).Value = 1 Then
           B = B + 1
        End If
    Next A
    If B > 0 Then
       FraRegistro.Visible = True
       TxtChave = ""
       ListaChave.Clear
       CmdOK.Enabled = True
       CmdExcluir.Enabled = True
    End If
       
    If B <> 1 Or ChkTipo(5).Value = 1 Or ChkTipo(6).Value = 1 Then
        FraRegistro.Visible = False
        ChkLimpar.Visible = True
        ChkRegistro.Value = 0
        TxtChave = ""
        ListaChave.Clear
        FraRegistro.Height = 350
    End If
    
    If ChkRegistro.Value = Checked And ListaChave.ListCount = 0 Then
       CmdOK.Enabled = False
       CmdExcluir.Enabled = False
    End If

End Sub
Private Sub ChkRegistro_Click()
    '****************************************************************************************************************************
    If PLstCount(ListaEmpresa) = 0 And ChkRegistro.Value = 1 Then
        Mensagem = "Selecione pelo menos uma empresa"
        Me.Hide
        Screen.MousePointer = 0
        MsgBox Mensagem, vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        TxtChave = ""
        ListaChave.Clear
        ListaEmpresa.SetFocus
        ChkRegistro.Value = 0
        If TxtChave.Visible = True And ListaChave.ListCount = 0 Then
            CmdOK.Enabled = False
            CmdExcluir.Enabled = False
        End If
        Exit Sub
    End If
    If ChkRegistro.Value = 1 Then
        FraRegistro.Height = 2180
        ChkLimpar.Value = 0
        ChkLimpar.Visible = False
        CmdExcluir.Enabled = False
        CmdOK.Enabled = False
        TxtChave.SetFocus
    Else
        FraRegistro.Height = 350
        ChkLimpar.Visible = True
        TxtChave = ""
        ListaChave.Clear
        CmdExcluir.Enabled = True
        CmdOK.Enabled = True
        If TxtChave.Visible = True And ListaChave.ListCount = 0 Then
            CmdOK.Enabled = False
            CmdExcluir.Enabled = False
        End If
    End If
    TestaChk
    '****************************************************************************************************************************
End Sub
Private Sub ChkTodosCadastrais_Click()
    If ChkTodosCadastrais.Value = 1 Then
       For A = 0 To ListaCadastral.ListCount - 1
           ListaCadastral.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaCadastral.ListCount - 1
           ListaCadastral.Selected(A) = False
       Next A
    End If
    ListaCadastral.TopIndex = 0
    ListaCadastral.ListIndex = -1
End Sub
'********************************************************************************************************************************
Private Sub ListaCadastral_Click()
    If GerarEstoqueFiscal <> "X" Then
       ListaCadastral.Selected(7) = False
    End If
End Sub
'********************************************************************************************************************************
Private Sub TxtChave_GotFocus()
    '****************************************************************************************************************************
    TxtChave.SelStart = 0
    TxtChave.SelLength = Len(TxtChave)
End Sub
Private Sub TxtChave_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: ListaChave.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtChave_LostFocus()
    If TxtChave <> "" Then
        '****************************************************************************************************************************
        Mensagem = ""
        '****************************************************************************************************************************
        If ChkTipo(1).Value = 1 Then
            SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + Chr(13)
            SQL = SQL + " WHERE   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Mensagem = "Não cadastrado Gems para esta chave registro"
            Else
                EmpresaTxtChave = VinculoEmpresa(TblCons("Empresa"), "Destino")
                Set TblCons = Nothing
                SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + Chr(13)
                SQL = SQL + " WHERE   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
                SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
                SQL = SQL + " AND   Empresa IN ("
                For A = 0 To ListaEmpresa.ListCount - 1
                    If ListaEmpresa.Selected(A) = True Then
                       EmpresaOrigem = VinculoEmpresa(Left(ListaEmpresa.List(A), 2), "Origem")
                       SQL = SQL + CStr(EmpresaOrigem) + ","
                    End If
                Next A
                SQL = Left(SQL, Len(SQL) - 1) + ")" + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Mensagem = "Chave registro Gems não pertence" + Chr(13) + " a uma das empresas selecionadas..."
                End If
            End If
            Set TblCons = Nothing
        End If
        If ChkTipo(2).Value = 1 Then
            SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + Chr(13)
            SQL = SQL + " WHERE   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Mensagem = "Não cadastrado Pedido para esta chave registro"
            Else
                EmpresaTxtChave = VinculoEmpresa(TblCons("Empresa"), "Destino")
                Set TblCons = Nothing
                SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + Chr(13)
                SQL = SQL + " WHERE   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
                SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
                SQL = SQL + " AND   Empresa IN ("
                For A = 0 To ListaEmpresa.ListCount - 1
                    If ListaEmpresa.Selected(A) = True Then
                       EmpresaOrigem = VinculoEmpresa(Left(ListaEmpresa.List(A), 2), "Origem")
                       SQL = SQL + CStr(EmpresaOrigem) + ","
                    End If
                Next A
                SQL = Left(SQL, Len(SQL) - 1) + ")" + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Mensagem = "Chave registro Pedido não pertence" + Chr(13) + " a uma das empresas selecionadas..."
                End If
            End If
            Set TblCons = Nothing
        End If
        If ChkTipo(3).Value = 1 Then
            SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF" + Link + Chr(13)
            SQL = SQL + " WHERE   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Mensagem = "Não cadastrado Ecf para esta chave registro"
            Else
                EmpresaTxtChave = VinculoEmpresa(TblCons("Empresa"), "Destino")
                Set TblCons = Nothing
                SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF" + Link + Chr(13)
                SQL = SQL + " WHERE   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
                SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
                SQL = SQL + " AND   Empresa IN ("
                For A = 0 To ListaEmpresa.ListCount - 1
                    If ListaEmpresa.Selected(A) = True Then
                       EmpresaOrigem = VinculoEmpresa(Left(ListaEmpresa.List(A), 2), "Origem")
                       SQL = SQL + CStr(EmpresaOrigem) + ","
                    End If
                Next A
                SQL = Left(SQL, Len(SQL) - 1) + ")" + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Mensagem = "Chave registro Ecf não pertence" + Chr(13) + " a uma das empresas selecionadas..."
                End If
            End If
            Set TblCons = Nothing
        End If
        If ChkTipo(4).Value = 1 Then
            SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
            SQL = SQL + " WHERE   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
            SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Mensagem = "Não cadastrado Mip para esta chave registro"
            Else
                EmpresaTxtChave = VinculoEmpresa(TblCons("Empresa"), "Destino")
                Set TblCons = Nothing
                SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
                SQL = SQL + " WHERE   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
                SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
                SQL = SQL + " AND   Empresa IN ("
                For A = 0 To ListaEmpresa.ListCount - 1
                    If ListaEmpresa.Selected(A) = True Then
                       EmpresaOrigem = VinculoEmpresa(Left(ListaEmpresa.List(A), 2), "Origem")
                       SQL = SQL + CStr(EmpresaOrigem) + ","
                    End If
                Next A
                SQL = Left(SQL, Len(SQL) - 1) + ")" + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                   Mensagem = "Chave registro Mip não pertence" + Chr(13) + " a uma das empresas selecionadas..."
                End If
            End If
            Set TblCons = Nothing
        End If
        If Mensagem <> "" Then
           TxtChaveDisp
        Else
           ListaChave_Add
        End If
    End If
End Sub
Private Sub TxtChaveDisp()
    DoEvents
    Me.Hide
    Screen.MousePointer = 0
    MsgBox Mensagem, vbExclamation, "Atenção !!!"
    Me.Show: DoEvents
End Sub
Private Sub ListaChave_Add()
    If TxtChave = "" Then Exit Sub
    If Mensagem <> "" Then Exit Sub
    For A = 0 To ListaChave.ListCount - 1
        If ListaChave.List(A) = EmpresaTxtChave + "-" + TxtChave Then
           TxtChave = ""
           Exit Sub
        End If
    Next A
    ListaChave.AddItem (EmpresaTxtChave + "-" + TxtChave)
    If ListaChave.ListCount <> 0 Then
       CmdOK.Enabled = True
    Else
       CmdOK.Enabled = False
    End If
    If ListaChave.ListCount = 0 Then
       CmdOK.Enabled = False
    End If
    TxtChave = ""
    TxtChave.SetFocus
End Sub
Private Sub ListaChave_DblClick()
    ListaChave.RemoveItem (ListaChave.ListIndex)
    If ListaChave.ListCount <> 0 Then
       CmdOK.Enabled = True
    Else
       CmdOK.Enabled = False
    End If
End Sub
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
        If Format(TxtDataIni, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataIni = DataIni: TxtDataIni.SetFocus
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then CmdOK.SetFocus
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdOK.SetFocus
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        If Format(TxtDataFin, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataFin = DataFin: TxtDataFin.SetFocus
        If Right(TxtDataIni, 7) <> Right(TxtDataFin, 7) Then
           TxtDataIni.SetFocus
        End If
    End If
End Sub
Private Sub CmdCadastrais_Click()
    If PLstCount(ListaCadastral) = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma opção" + Chr(13) + "de importação dos dados cadastrais.", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        ListaCadastral.SetFocus
        Exit Sub
    End If
    Dim A_Tab                                                                       As Integer
    Dim A_Loop                                                                      As Single
    '****************************************************************************************************************************
    If BlqTest(True) = True Then
        Exit Sub
    End If
    '****************************************************************************************************************************
    FraCarga.Visible = False
    FraData.Visible = False
    '****************************************************************************************************************************
    CmdOK.Enabled = False
    CmdExcluir.Enabled = False
    FraCod.Enabled = False
    FraData.Enabled = False
    '****************************************************************************************************************************
    FraCarga.Visible = False
    CmdCadastrais.Enabled = False
    CmdOK.Enabled = False
    CmdExcluir.Enabled = False
    CmdCancel.Enabled = False
    CmdLiberar.Enabled = False
    CmdExcluir.Enabled = False
    '****************************************************************************************************************************
    LblMens.Visible = True
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM   LivCfop WHERE  Codigo=" + MSqlStr("9999") + Chr(13)
    Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
    If TblConsCfop.EOF Then
        SQL = "INSERT INTO LIVCFOP(CODIGO,CFOPST,NOME,SERVICO,CODBASECRED,CIAP) VALUES('9999','9999','SEM MOVIMENTO FISCAL','','','')" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblConsCfop = Nothing
    '****************************************************************************************************************************
    '********************************************* CARTÕES DEB/CREDOPERADORAS DE CARTÃO *****************************************
    '****************************************************************************************************************************
    If ListaCadastral.Selected(0) = True Or ListaCadastral.Selected(6) = True Then
        '************************************************************************************************************************
        LblMens.Caption = "OPERADORAS-ANALISANDO": DoEvents
        '************************************************************************************************************************
        SuperusOperadora
        '************************************************************************************************************************
        LblMens.Caption = " OPERADORAS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " DELETE CCCOperadora" + Chr(13)
        SQL = SQL + " WHERE  Referencia IS NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + "  SUBSTR(B.Nome,1,20)AS Nome," + Chr(13)
        SQL = SQL + "  NULL AS Status," + Chr(13)
        SQL = SQL + "  NULL AS Banco," + Chr(13)
        SQL = SQL + " " + MSqlStr(String(99, "X")) + " AS Empresas," + Chr(13)
        SQL = SQL + "  P.Codigo AS Fornecedor," + Chr(13)
        SQL = SQL + "  P.Pessoas AS Referencia," + Chr(13)
        SQL = SQL + "  B.Dc" + Chr(13)
        SQL = SQL + "  FROM   T" + UsuarioCodigo + "_SuperusOperadoraTmp B," + Chr(13)
        SQL = SQL + "         CodPessoas P" + Chr(13)
        SQL = SQL + "  WHERE  B.Referencia=P.Pessoas" + Chr(13)
        SQL = SQL + "  AND    P.Tipo='FOR'" + Chr(13)
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        LblDispMns = ""
        LblDispMns.Visible = True
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                LblDispMns = "IGUALANDO OPERADORA: " + CStr(TblCons("Referencia"))
                DoEvents
                '****************************************************************************************************************
                SQL = " UPDATE CCCOperadora SET" + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(TblCons("Nome")) + " , " + Chr(13)
                SQL = SQL + " Status = " + MSqlStr(TblCons("Status")) + " , " + Chr(13)
                SQL = SQL + " Banco = " + MSqlStr(TblCons("Banco")) + " , " + Chr(13)
                SQL = SQL + " Empresas = " + MSqlStr(TblCons("Empresas")) + " , " + Chr(13)
                SQL = SQL + " Fornecedor = " + MSqlStr(TblCons("Fornecedor")) + " , " + Chr(13)
                SQL = SQL + " Referencia = " + MSqlStr(TblCons("Referencia")) + " , " + Chr(13)
                SQL = SQL + " DC = " + MSqlStr(TblCons("DC")) + "   " + Chr(13)
                SQL = SQL + " WHERE Referencia = " + MSqlStr(TblCons("Referencia"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        '************************************************************************************************************************
        Set TblCons = Nothing
        LblDispMns.Visible = False
        '************************************************************************************************************************
        LblMens.Caption = "OPERADORAS-INCLUINDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Referencia" + Chr(13)
        SQL = SQL + "  FROM   " + "T" + UsuarioCodigo + "_SuperusOperadoraTmp" + Chr(13)
        SQL = SQL + "  MINUS" + Chr(13)
        SQL = SQL + "  SELECT TO_NUMBER(Referencia)" + Chr(13)
        SQL = SQL + "  FROM   CCCOperadora" + Chr(13)
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        LblDispMns = ""
        LblDispMns.Visible = True
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                LblDispMns = "OPERADORA : " + CStr(TblCons("Referencia")) + "  SUPERUS : " + CStr(TblCons("Referencia"))
                DoEvents
                '****************************************************************************************************************
                SQL = " SELECT Codigo" + Chr(13)
                SQL = SQL + " FROM CCCOperadora" + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Referencia"))
                Set TblConsExist = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                If TblConsExist.EOF Then
                    SQL = " INSERT INTO CCCOperadora(" + Chr(13)
                    SQL = SQL + " Codigo," + Chr(13)
                    SQL = SQL + " Nome," + Chr(13)
                    SQL = SQL + " Status," + Chr(13)
                    SQL = SQL + " Banco," + Chr(13)
                    SQL = SQL + " Empresas," + Chr(13)
                    SQL = SQL + " Fornecedor," + Chr(13)
                    SQL = SQL + " Referencia," + Chr(13)
                    SQL = SQL + " DC)" + Chr(13)
                    SQL = SQL + " SELECT " + Chr(13)
                    SQL = SQL + "  " + MSqlStr(TblCons("Referencia")) + " AS Codigo," + Chr(13)
                    SQL = SQL + " SUBSTR(B.Nome,1,20)AS Nome," + Chr(13)
                    SQL = SQL + " NULL AS Status," + Chr(13)
                    SQL = SQL + " NULL AS Banco," + Chr(13)
                    SQL = SQL + " " + MSqlStr(String(99, "X")) + " AS Empresa," + Chr(13)
                    SQL = SQL + " P.Codigo AS Fornecedor," + Chr(13)
                    SQL = SQL + " P.Pessoas AS Referencia," + Chr(13)
                    SQL = SQL + " B.Dc" + Chr(13)
                    SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_SuperusOperadoraTmp B," + Chr(13)
                    SQL = SQL + "        CodPessoas P" + Chr(13)
                    SQL = SQL + " WHERE  B.Referencia=P.Pessoas" + Chr(13)
                    SQL = SQL + " AND    P.Tipo='FOR'" + Chr(13)
                    SQL = SQL + " AND    B.Referencia=" + MSqlStr(TblCons("Referencia")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                Set TblConsExist = Nothing
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        LblDispMns.Visible = False
        '************************************************************************************************************************
        LblMens.Caption = "CARTÕES-INCLUINDO": DoEvents
        '************************************************************************************************************************
        If ListaCadastral.Selected(0) = True Then
            '********************************************************************************************************************
            Cartao
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '********************************************* CEPS ATIVOS ******************************************************************
    '****************************************************************************************************************************
    If ListaCadastral.Selected(1) = True Then
        '************************************************************************************************************************
        AtualizaCepFornecedor
        '************************************************************************************************************************
        AtualizaCepDestinatario
        '************************************************************************************************************************
        SQL = " UPDATE Cep SET Nome='NÃO CADASTRADO',UF='XX' WHERE  CODIGO='00000000'": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '********************************************* CEPS PADRÃO ******************************************************************
    '****************************************************************************************************************************
    If ListaCadastral.Selected(2) = True Then
        '************************************************************************************************************************
        AjustaCep
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '********************************************* DESTINATARIOS ****************************************************************
    '****************************************************************************************************************************
    If ListaCadastral.Selected(3) = True Then
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-ANALISANDO": DoEvents
        '************************************************************************************************************************
        SuperusDestinatario
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)
        SQL = SQL + " B.Tipo," + Chr(13)
        SQL = SQL + " B.FisJur," + Chr(13)
        SQL = SQL + " B.CnpjCpf," + Chr(13)
        SQL = SQL + " B.IeRg," + Chr(13)
        SQL = SQL + " SUBSTR(B.Nome,1,28) AS Nome," + Chr(13)
        SQL = SQL + " B.NomeFat," + Chr(13)
        SQL = SQL + " B.Endereco," + Chr(13)
        SQL = SQL + " B.Numero," + Chr(13)
        SQL = SQL + " B.Bairro," + Chr(13)
        SQL = SQL + " NVL(B.Cep,'00000000') AS Cep," + Chr(13)
        SQL = SQL + " B.CodMunicipio," + Chr(13)
        SQL = SQL + " B.CodPais," + Chr(13)
        SQL = SQL + " B.Local" + Chr(13)
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_SuperusDestinatarioTmp B," + Chr(13)
        SQL = SQL + "       CodPessoas P" + Chr(13)
        SQL = SQL + " WHERE  B.Referencia=P.Pessoas" + Chr(13)
        SQL = SQL + " AND    P.Tipo='DES'" + Chr(13)
        '****************************************************************************************************************************
        SQL = SQL + " MINUS" + Chr(13)
        '****************************************************************************************************************************
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " A.Codigo," + Chr(13)
        SQL = SQL + " A.Tipo," + Chr(13)
        SQL = SQL + " A.FisJur," + Chr(13)
        SQL = SQL + " A.CnpjCpf," + Chr(13)
        SQL = SQL + " A.IeRg," + Chr(13)
        SQL = SQL + " A.Nome," + Chr(13)
        SQL = SQL + " A.NomeFat," + Chr(13)
        SQL = SQL + " A.Endereco," + Chr(13)
        SQL = SQL + " A.Numero," + Chr(13)
        SQL = SQL + " A.Bairro," + Chr(13)
        SQL = SQL + " A.Cep," + Chr(13)
        SQL = SQL + " A.CodMunicipio," + Chr(13)
        SQL = SQL + " A.CodPais," + Chr(13)
        SQL = SQL + " A.Local" + Chr(13)
        SQL = SQL + " FROM CadDestinatario A" + Chr(13)
        '****************************************************************************************************************************
        TermometroII.Min = 0
        TermometroII.Value = 0
        TermometroII.Max = PSqlCount(SQL)
        TermometroII.Visible = True
        '****************************************************************************************************************************
        Set TblConsExist = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If Not (TblConsExist.EOF) Then
            TblConsExist.MoveFirst
            While Not (TblConsExist.EOF)
                '*************************************************************************************************************
                TermometroII.Value = TermometroII.Value + 1
                '*************************************************************************************************************
                SQL = " UPDATE CadDestinatario SET" + Chr(13)
                SQL = SQL + " Tipo = " + MSqlStr(TblConsExist("Tipo")) + "," + Chr(13)
                SQL = SQL + " FisJur = " + MSqlStr(TblConsExist("FisJur")) + "," + Chr(13)
                SQL = SQL + " CnpjCpf = " + MSqlStr(TblConsExist("CnpjCpf")) + "," + Chr(13)
                SQL = SQL + " IeRg = " + MSqlStr(TblConsExist("IeRg")) + "," + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(TblConsExist("Nome")) + "," + Chr(13)
                SQL = SQL + " NomeFat = " + MSqlStr(TblConsExist("NomeFat")) + "," + Chr(13)
                SQL = SQL + " Endereco = " + MSqlStr(TblConsExist("Endereco")) + "," + Chr(13)
                SQL = SQL + " Numero = " + MSqlStr(TblConsExist("Numero")) + "," + Chr(13)
                SQL = SQL + " Bairro = " + MSqlStr(TblConsExist("Bairro")) + "," + Chr(13)
                SQL = SQL + " Cep = " + MSqlStr(TblConsExist("Cep")) + "," + Chr(13)
                SQL = SQL + " CodMunicipio = " + MSqlStr(TblConsExist("CodMunicipio")) + "," + Chr(13)
                SQL = SQL + " CodPais = " + MSqlStr(TblConsExist("CodPais")) + "," + Chr(13)
                SQL = SQL + " Local = " + MSqlStr(TblConsExist("Local")) + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsExist("Codigo"))
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                TblConsExist.MoveNext
                '*************************************************************************************************************
            Wend
        End If
        '****************************************************************************************************************************
        Set TblConsExist = Nothing
        '****************************************************************************************************************************
        TermometroII.Visible = False
        '****************************************************************************************************************************
        '************************************************************************************************************************
        SQL = " UPDATE CodPessoas SET" + Chr(13)
        SQL = SQL + "  Pessoas = 0 " + Chr(13)
        SQL = SQL + "  WHERE  Tipo='DES'" + Chr(13)
        SQL = SQL + "  AND Codigo NOT IN (SELECT Codigo FROM CadDestinatario)"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-INCLUINDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Referencia" + Chr(13)
        SQL = SQL + "  FROM   " + "T" + UsuarioCodigo + "_SuperusDestinatarioTmp" + Chr(13)
        SQL = SQL + "  MINUS" + Chr(13)
        SQL = SQL + "  SELECT Pessoas" + Chr(13)
        SQL = SQL + "  FROM   CodPessoas" + Chr(13)
        SQL = SQL + "  WHERE  Tipo='DES'" + Chr(13)
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        LblDispMns = ""
        LblDispMns.Visible = True
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                CodLinner = PFormat(TblCons("Referencia"), "#####-#")
                SQL = " SELECT Codigo FROM   CadDestinatario" + Chr(13)
                SQL = SQL + " WHERE  Codigo=" + MSqlStr(CodLinner) + Chr(13)
                Set TblConsFor = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsFor.EOF) Then
                    SQL = " SELECT CodLinner" + Chr(13)
                    SQL = SQL + " FROM   (" + Chr(13)
                    SQL = SQL + "       SELECT SUBSTR(LPAD(Lin,6,'0'),1,5)||'-'||SUBSTR(LPAD(Lin,6,'0'),6,1) AS CodLinner" + Chr(13)
                    SQL = SQL + "       FROM   (" + Chr(13)
                    SQL = SQL + "               SELECT ROW_NUMBER () OVER (ORDER BY 0) AS Lin" + Chr(13)
                    SQL = SQL + "               FROM   " + CaminhoSistemaTerceiros + ".Pessoas" + Link + Chr(13)
                    SQL = SQL + "            ) A" + Chr(13)
                    SQL = SQL + "       WHERE  Lin>10" + Chr(13)
                    SQL = SQL + "       MINUS" + Chr(13)
                    SQL = SQL + "       SELECT Codigo" + Chr(13)
                    SQL = SQL + "       FROM   CadDestinatario" + Chr(13)
                    SQL = SQL + "     ) B" + Chr(13)
                    SQL = SQL + " WHERE  ROWNUM=1" + Chr(13)
                    Set TblConsCodLinner = AbreTabela.SqlSELECT(SQL)
                    CodLinner = TblConsCodLinner("CodLinner")
                    Set TblConsCodLinner = Nothing
                End If
                Set TblConsFor = Nothing
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                LblDispMns = "DESTINATARIO : " + CodLinner + "  SUPERUS : " + CStr(TblCons("Referencia"))
                DoEvents
                '****************************************************************************************************************
                SQL = " INSERT INTO CadDestinatario(" + Chr(13)
                SQL = SQL + " Codigo," + Chr(13)
                SQL = SQL + " Tipo," + Chr(13)
                SQL = SQL + " FisJur," + Chr(13)
                SQL = SQL + " CnpjCpf," + Chr(13)
                SQL = SQL + " IeRg," + Chr(13)
                SQL = SQL + " Nome," + Chr(13)
                SQL = SQL + " NomeFat," + Chr(13)
                SQL = SQL + " Endereco," + Chr(13)
                SQL = SQL + " Numero," + Chr(13)
                SQL = SQL + " Bairro," + Chr(13)
                SQL = SQL + " Cep," + Chr(13)
                SQL = SQL + " CodMunicipio," + Chr(13)
                SQL = SQL + " CodPais," + Chr(13)
                SQL = SQL + " Local)" + Chr(13)
                SQL = SQL + " SELECT " + Chr(13)
                SQL = SQL + "  " + MSqlStr(CodLinner) + " AS Codigo," + Chr(13)
                SQL = SQL + " Tipo," + Chr(13)
                SQL = SQL + " FisJur," + Chr(13)
                SQL = SQL + " CnpjCpf," + Chr(13)
                SQL = SQL + " IeRg," + Chr(13)
                SQL = SQL + " SUBSTR(Nome,1,28)," + Chr(13)
                SQL = SQL + " NomeFat," + Chr(13)
                SQL = SQL + " Endereco," + Chr(13)
                SQL = SQL + " Numero," + Chr(13)
                SQL = SQL + " Bairro," + Chr(13)
                SQL = SQL + " NVL(Cep,'00000000')," + Chr(13)
                SQL = SQL + " CodMunicipio," + Chr(13)
                SQL = SQL + " CodPais," + Chr(13)
                SQL = SQL + " Local" + Chr(13)
                SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_SuperusDestinatarioTmp" + Chr(13)
                SQL = SQL + " WHERE  Referencia=" + MSqlStr(TblCons("Referencia")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " SELECT Codigo FROM   CodPessoas" + Chr(13)
                SQL = SQL + " WHERE  Codigo=" + MSqlStr(CodLinner) + Chr(13)
                SQL = SQL + " AND    Tipo='DES'" + Chr(13)
                Set TblConsCodPessoas = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsCodPessoas.EOF) Then
                    '************************************************************************************************************
                    SQL = " UPDATE CodPessoas SET" + Chr(13)
                    SQL = SQL + " Pessoas=" + MSqlStr(TblCons("Referencia")) + Chr(13)
                    SQL = SQL + " WHERE  Codigo=" + MSqlStr(CodLinner) + Chr(13)
                    SQL = SQL + " AND    Tipo='DES'" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                Else
                    '************************************************************************************************************
                    SQL = " INSERT INTO CodPessoas(Tipo,Codigo,Pessoas)" + Chr(13)
                    SQL = SQL + " VALUES('DES'," + MSqlStr(CodLinner) + "," + MSqlStr(TblCons("Referencia")) + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                End If
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
            '********************************************************************************************************************
            LblDispMns.Visible = False
            '********************************************************************************************************************
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-EXCLUINDO CEPs": DoEvents
        '************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_TMP" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-CRIANDO TABELA": DoEvents
        '************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_TMP(CEP VARCHAR(8))" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-CRIANDO INDICES CEPs": DoEvents
        '************************************************************************************************************************
        SQL = "CREATE INDEX I" + "T" + UsuarioCodigo + "_X_TMP ON " + "T" + UsuarioCodigo + "_TMP(CEP)COMPUTE STATISTICS NOLOGGING" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-ANALISANDO NOVOS CEPs": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadDestinatario SET CEP='00000000' WHERE  TRIM(CEP)IS NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT '99'||REPLACE(F.CODIGO,'-','')AS Codigo,P.CIDADE AS Nome,P.Endereco AS Endereco,P.Bairro AS Bairro,P.Uf AS UF" + Chr(13)
        SQL = SQL + " FROM   CadDestinatario F," + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + "  P" + Chr(13)
        SQL = SQL + " WHERE  F.CEP='00000000'" + Chr(13)
        SQL = SQL + " AND    REPLACE(F.CODIGO,'-','')=P.CODIGO" + Chr(13)
        SQL = SQL + " AND    '99'||REPLACE(F.CODIGO,'-','') IN (" + Chr(13)
        SQL = SQL + "                                           SELECT CEP FROM   (" + Chr(13)
        SQL = SQL + "                                                             SELECT '99'||REPLACE(F.CODIGO,'-','')AS CEP" + Chr(13)
        SQL = SQL + "                                                             FROM   CadDestinatario F," + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + "  P" + Chr(13)
        SQL = SQL + "                                                             WHERE  F.CEP='00000000'" + Chr(13)
        SQL = SQL + "                                                             AND    REPLACE(F.CODIGO,'-','')=P.CODIGO" + Chr(13)
        SQL = SQL + "                                                             MINUS" + Chr(13)
        SQL = SQL + "                                                             SELECT CODIGO FROM   CEP" + Chr(13)
        SQL = SQL + "                                                            ) A" + Chr(13)
        SQL = SQL + "                                          )" + Chr(13)
        SQL = SQL + " ORDER BY F.CODIGO" + Chr(13)
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                SQL = " SELECT Codigo FROM   CEP WHERE  Codigo=" + MSqlStr(TblCons("Codigo")) + Chr(13)
                Set TblConsCep = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                LblMens.Caption = " DESTINATARIOS-NOVOS CEPs:" + TblCons("Codigo"): DoEvents
                '****************************************************************************************************************
                If TblConsCep.EOF Then
                    SQL = " INSERT INTO CEP(Codigo,Nome,Endereco,Bairro,UF,Pais) VALUES(" + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Codigo")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Nome")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Endereco")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Bairro")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("UF")) + "," + Chr(13)
                    SQL = SQL + MSqlStr("1058") + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE CadDestinatario SET CEP=" + MSqlStr(TblCons("Codigo")) + " WHERE  Codigo=" + MSqlStr(PFormat(Mid(TblCons("Codigo"), 3), "#####-#")): AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                End If
                Set TblConsCep = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_TMP" + Chr(13)
        SQL = SQL + " SELECT CEP FROM   CadDestinatario" + Chr(13)
        SQL = SQL + " MINUS" + Chr(13)
        SQL = SQL + " SELECT CODIGO FROM   CEP" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " DESTINATARIOS-INCLUINDO CEPs": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT * FROM   " + "T" + UsuarioCodigo + "_TMP" + Chr(13)
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                CepPadrao = TblCons("Cep"): VerCepPadrao
                '****************************************************************************************************************
                LblMens.Caption = "CEP : " + CepPadrao + " DESTINATARIOS...": DoEvents
                '****************************************************************************************************************
                SQL = " SELECT Codigo FROM   CEP WHERE  Codigo=" + MSqlStr(CepPadrao) + Chr(13)
                Set TblConsCep = AbreTabela.SqlSELECT(SQL)
                If TblConsCep.EOF Then
                    SQL = " SELECT UF FROM   CEP WHERE  SUBSTR(Codigo,1,2)=" + MSqlStr(Mid(CepPadrao, 1, 2)) + Chr(13)
                    Set TblConsCepUF = AbreTabela.SqlSELECT(SQL)
                    If TblConsCepUF.EOF Then
                        UF = EmpresaUF
                    Else
                        UF = TblConsCepUF("UF")
                    End If
                    Set TblConsCepUF = Nothing
                    SQL = "INSERT INTO CEP(Codigo,Nome,UF,Pais) VALUES(" + MSqlStr(CepPadrao) + ",'NÃO CADASTRADO','" + UF + "','1058" + "')" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsCep = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        SQL = " UPDATE CadDestinatario SET Ativo='X' WHERE  Ativo IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET FisJur='J' WHERE  FisJur IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET CnpjCpf='00.000.000/0000-00' WHERE  CnpjCpf IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET IeRg='ISENTO' WHERE  IeRg IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Nome='SEM NOME' WHERE  Nome IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET NomeFat='SEM NOME' WHERE  NomeFat IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Endereco='SEM ENDEREÇO'  WHERE  Endereco IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Numero='S/N' WHERE  Numero IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Bairro='CENTRO' WHERE  Bairro IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Cep='0000000' WHERE  Cep IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadDestinatario SET Local='00' WHERE  Local IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE Cep SET Nome='NÃO CADASTRADO',UF='XX' WHERE  CODIGO='00000000'": AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '********************************************* EQUIPAMENTOS ECF *************************************************************
    '****************************************************************************************************************************
    If ListaCadastral.Selected(4) = True Then
        '************************************************************************************************************************
        LblMens.Caption = " AJUSTANDO CADASTROS DE LIVECFs": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " DISTINCT P.ModeloEquipamento AS Fabricante," + Chr(13)
        SQL = SQL + " P.ModeloEquipamento AS Modelo," + Chr(13)
        SQL = SQL + " '01/01/2000' AS Aquisicao," + Chr(13)
        SQL = SQL + " P.NumeroSerie AS Serial," + Chr(13)
        SQL = SQL + " P.Pdv AS Ecf," + Chr(13)
        SQL = SQL + " V.Empresa AS Empresa," + Chr(13)
        SQL = SQL + " P.ModDocFiscal AS ModDocFiscal" + Chr(13)
        SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".Lojas_Pdv" + Link + "  P" + Chr(13)
        SQL = SQL + " INNER JOIN " + CaminhoSistemaTerceiros + ".Loja" + Link + "  L" + Chr(13)
        SQL = SQL + " ON P.Loja=L.Codigo" + Chr(13)
        SQL = SQL + " INNER JOIN " + CaminhoSistemaTerceiros + ".Loja" + Link + "  LN" + Chr(13)
        SQL = SQL + " On LN.Codigo=CASE" + Chr(13)
        SQL = SQL + " WHEN NVL(L.LojaNota,0)>0 THEN" + Chr(13)
        SQL = SQL + " L.LojaNota" + Chr(13)
        SQL = SQL + " ELSE L.Codigo END" + Chr(13)
        SQL = SQL + " INNER JOIN VinculoEmpresa V" + Chr(13)
        SQL = SQL + " ON LN.NumeroLoja=TO_NUMBER(V.Empresa)" + Chr(13)
        SQL = SQL + " WHERE  P.Status<>'I'" + Chr(13)
        SQL = SQL + " ORDER BY V.Empresa,P.Pdv" + Chr(13)
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                '****************************************************************************************************************
                If (IsNull(TblCons("Serial"))) Then
                    MsgBox " Consta para o PDV " + CStr(TblCons("Ecf")) + " sem numero de serie.Verifique!", vbInformation, "Atenção !!!"
                    GoTo Equipamentos
                End If
                Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblCons("Empresa")), "####"), "Emp"), "##")
                SQL = " SELECT Ecf,Empresa,Serial,Fabricante,Aquisicao,Modelo" + Chr(13)
                SQL = SQL + " FROM   LivEcf" + Chr(13)
                SQL = SQL + " WHERE  Empresa=" + MSqlStr(PFormat(Empresa, "##")) + Chr(13)
                SQL = SQL + " AND    Ecf=" + MSqlStr(PFormat(TblCons("Ecf"), "###")) + Chr(13)
                Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
                If TblCons("ModDocFiscal") = "59" Then
                    Serial = Right(PFormat(MLeft(TblCons("Serial"), "-"), "{####################}"), 9)
                Else
                    Serial = TblCons("Serial")
                End If
                If Not (TblConsEcf.EOF) Then
                    SQL = " UPDATE LivEcf SET" + Chr(13)
                    SQL = SQL + " Tipo=" + MSqlStr(TblCons("ModDocFiscal")) + "," + Chr(13)
                    SQL = SQL + " Serial=" + MSqlStr(Serial) + "," + Chr(13)
                    SQL = SQL + " Fabricante=" + MSqlStr(TblCons("Fabricante")) + "," + Chr(13)
                    SQL = SQL + " Aquisicao=" + MSqlDat(TblCons("Aquisicao")) + "," + Chr(13)
                    SQL = SQL + " Modelo=" + MSqlStr(TblCons("Modelo")) + Chr(13)
                    SQL = SQL + " WHERE  Empresa=" + MSqlStr(PFormat(TblCons("Empresa"), "##")) + Chr(13)
                    SQL = SQL + " AND    Ecf=" + MSqlStr(PFormat(TblCons("Ecf"), "###")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " INSERT INTO LivEcf(Ecf,Empresa,Serial,Fabricante,Aquisicao,Modelo,Tipo) VALUES " + Chr(13)
                    SQL = SQL + "(" + Chr(13)
                    SQL = SQL + MSqlStr(PFormat(TblCons("Ecf"), "###")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(PFormat(Empresa, "##")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(Serial) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Fabricante")) + "," + Chr(13)
                    SQL = SQL + MSqlDat(TblCons("Aquisicao")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Modelo")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("ModDocFiscal")) + Chr(13)
                    SQL = SQL + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
Equipamentos:
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '********************************************* FORNECEDORES *****************************************************************
    '****************************************************************************************************************************
    If ListaCadastral.Selected(5) = True Then
        '************************************************************************************************************************
        LblMens.Caption = "FORNECEDORES-ANALISANDO": DoEvents
        '************************************************************************************************************************
        SuperusFornecedor
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)
        SQL = SQL + " B.Ativo," + Chr(13)
        SQL = SQL + " B.Tipo," + Chr(13)
        SQL = SQL + " B.Simples," + Chr(13)
        SQL = SQL + " B.TipoPagamento," + Chr(13)
        SQL = SQL + " B.FisJur," + Chr(13)
        SQL = SQL + " B.CnpjCpf," + Chr(13)
        SQL = SQL + " B.IeRg," + Chr(13)
        SQL = SQL + " B.Caepf," + Chr(13)
        SQL = SQL + " SUBSTR(B.Nome,1,28) AS Nome," + Chr(13)
        SQL = SQL + " B.Razao," + Chr(13)
        SQL = SQL + " B.Endereco," + Chr(13)
        SQL = SQL + " B.Numero," + Chr(13)
        SQL = SQL + " B.Bairro," + Chr(13)
        SQL = SQL + " NVL(B.Cep,'00000000') AS Cep," + Chr(13)
        SQL = SQL + " B.CodMunicipio," + Chr(13)
        SQL = SQL + " B.CodPais," + Chr(13)
        SQL = SQL + " B.CreditoIcms," + Chr(13)
        SQL = SQL + " B.CreditoIpi," + Chr(13)
        SQL = SQL + " B.CreditoPis," + Chr(13)
        SQL = SQL + " B.CreditoCoFins," + Chr(13)
        SQL = SQL + " B.CreditoBaseCoFins," + Chr(13)
        SQL = SQL + " B.CreditoBasePis" + Chr(13)
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_SuperusFornecedorTmp B," + Chr(13)
        SQL = SQL + "      CodPessoas P" + Chr(13)
        SQL = SQL + " WHERE  B.Referencia=P.Pessoas" + Chr(13)
        SQL = SQL + " AND    P.Tipo='FOR'" + Chr(13)
        '****************************************************************************************************************************
        SQL = SQL + " MINUS" + Chr(13)
        '****************************************************************************************************************************
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " A.Codigo," + Chr(13)
        SQL = SQL + " A.Ativo," + Chr(13)
        SQL = SQL + " A.Tipo," + Chr(13)
        SQL = SQL + " A.Simples," + Chr(13)
        SQL = SQL + " A.TipoPagamento," + Chr(13)
        SQL = SQL + " A.FisJur," + Chr(13)
        SQL = SQL + " A.CnpjCpf," + Chr(13)
        SQL = SQL + " A.IeRg," + Chr(13)
        SQL = SQL + " A.Caepf," + Chr(13)
        SQL = SQL + " A.Nome," + Chr(13)
        SQL = SQL + " A.Razao," + Chr(13)
        SQL = SQL + " A.Endereco," + Chr(13)
        SQL = SQL + " A.Numero," + Chr(13)
        SQL = SQL + " A.Bairro," + Chr(13)
        SQL = SQL + " A.Cep," + Chr(13)
        SQL = SQL + " A.CodMunicipio," + Chr(13)
        SQL = SQL + " A.CodPais," + Chr(13)
        SQL = SQL + " A.CreditoIcms," + Chr(13)
        SQL = SQL + " A.CreditoIpi," + Chr(13)
        SQL = SQL + " A.CreditoPis," + Chr(13)
        SQL = SQL + " A.CreditoCoFins," + Chr(13)
        SQL = SQL + " A.CreditoBaseCoFins," + Chr(13)
        SQL = SQL + " A.CreditoBasePis" + Chr(13)
        SQL = SQL + " FROM CadFornecedor A" + Chr(13)
        '****************************************************************************************************************************
        TermometroII.Min = 0
        TermometroII.Value = 0
        TermometroII.Max = PSqlCount(SQL)
        TermometroII.Visible = True
        '****************************************************************************************************************************
        Set TblConsExist = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If Not (TblConsExist.EOF) Then
            TblConsExist.MoveFirst
            While Not (TblConsExist.EOF)
                '*************************************************************************************************************
                TermometroII.Value = TermometroII.Value + 1
                '*************************************************************************************************************
                SQL = " UPDATE CadFornecedor SET" + Chr(13)
                SQL = SQL + " Ativo = " + MSqlStr(TblConsExist("Ativo")) + "," + Chr(13)
                SQL = SQL + " Tipo = " + MSqlStr(TblConsExist("Tipo")) + "," + Chr(13)
                SQL = SQL + " Simples = " + MSqlStr(TblConsExist("Simples")) + "," + Chr(13)
                SQL = SQL + " FisJur = " + MSqlStr(TblConsExist("FisJur")) + "," + Chr(13)
                SQL = SQL + " CnpjCpf = " + MSqlStr(TblConsExist("CnpjCpf")) + "," + Chr(13)
                SQL = SQL + " IeRg = " + MSqlStr(TblConsExist("IeRg")) + "," + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(TblConsExist("Nome")) + "," + Chr(13)
                SQL = SQL + " Razao = " + MSqlStr(TblConsExist("Razao")) + "," + Chr(13)
                SQL = SQL + " Endereco = " + MSqlStr(TblConsExist("Endereco")) + "," + Chr(13)
                SQL = SQL + " Numero = " + MSqlStr(TblConsExist("Numero")) + "," + Chr(13)
                SQL = SQL + " Bairro = " + MSqlStr(TblConsExist("Bairro")) + "," + Chr(13)
                SQL = SQL + " Cep = " + MSqlStr(TblConsExist("Cep")) + "," + Chr(13)
                SQL = SQL + " CodMunicipio = " + MSqlStr(TblConsExist("CodMunicipio")) + "," + Chr(13)
                SQL = SQL + " CodPais = " + MSqlStr(TblConsExist("CodPais")) + "," + Chr(13)
                SQL = SQL + " CreditoIcms = " + MSqlNum(TblConsExist("CreditoIcms")) + "," + Chr(13)
                SQL = SQL + " CreditoIpi = " + MSqlNum(TblConsExist("CreditoIpi")) + "," + Chr(13)
                SQL = SQL + " CreditoPis = " + MSqlNum(TblConsExist("CreditoPis")) + "," + Chr(13)
                SQL = SQL + " CreditoCoFins = " + MSqlNum(TblConsExist("CreditoCoFins")) + "," + Chr(13)
                SQL = SQL + " CreditoBaseCoFins = " + MSqlNum(TblConsExist("CreditoBaseCoFins")) + "," + Chr(13)
                SQL = SQL + " CreditoBasePis = " + MSqlNum(TblConsExist("CreditoBasePis")) + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsExist("Codigo"))
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                TblConsExist.MoveNext
                '*************************************************************************************************************
            Wend
        End If
        '****************************************************************************************************************************
        Set TblConsExist = Nothing
        '****************************************************************************************************************************
        TermometroII.Visible = False
        '****************************************************************************************************************************
        '************************************************************************************************************************
        SQL = " UPDATE CodPessoas SET" + Chr(13)
        SQL = SQL + "  Pessoas = 0 " + Chr(13)
        SQL = SQL + "  WHERE  Tipo='FOR'" + Chr(13)
        SQL = SQL + "  AND Codigo NOT IN (SELECT Codigo FROM CadFornecedor)"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************

        '************************************************************************************************************************
        LblMens.Caption = "FORNECEDORES-INCLUINDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Referencia" + Chr(13)
        SQL = SQL + "  FROM   " + "T" + UsuarioCodigo + "_SuperusFornecedorTmp" + Chr(13)
        SQL = SQL + "  MINUS" + Chr(13)
        SQL = SQL + "  SELECT Pessoas" + Chr(13)
        SQL = SQL + "  FROM   CodPessoas" + Chr(13)
        SQL = SQL + "  WHERE  Tipo='FOR'" + Chr(13)
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        LblDispMns = ""
        LblDispMns.Visible = True
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                CodLinner = PFormat(TblCons("Referencia"), "#####-#")
                SQL = " SELECT Codigo FROM   CadFornecedor" + Chr(13)
                SQL = SQL + " WHERE  Codigo=" + MSqlStr(CodLinner) + Chr(13)
                Set TblConsFor = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsFor.EOF) Then
                    SQL = " SELECT CodLinner" + Chr(13)
                    SQL = SQL + " FROM   (" + Chr(13)
                    SQL = SQL + "       SELECT SUBSTR(LPAD(Lin,6,'0'),1,5)||'-'||SUBSTR(LPAD(Lin,6,'0'),6,1)AS CodLinner" + Chr(13)
                    SQL = SQL + "       FROM   (" + Chr(13)
                    SQL = SQL + "               SELECT ROW_NUMBER () OVER (ORDER BY 0) AS Lin" + Chr(13)
                    SQL = SQL + "               FROM   " + CaminhoSistemaTerceiros + ".Pessoas" + Link + Chr(13)
                    SQL = SQL + "            ) A" + Chr(13)
                    SQL = SQL + "       WHERE  Lin > 10" + Chr(13)
                    SQL = SQL + "       MINUS" + Chr(13)
                    SQL = SQL + "       SELECT Codigo" + Chr(13)
                    SQL = SQL + "       FROM   CadFornecedor" + Chr(13)
                    SQL = SQL + "     ) B" + Chr(13)
                    SQL = SQL + " WHERE  ROWNUM = 1" + Chr(13)
                    Set TblConsCodLinner = AbreTabela.SqlSELECT(SQL)
                    CodLinner = TblConsCodLinner("CodLinner")
                    Set TblConsCodLinner = Nothing
                End If
                Set TblConsFor = Nothing
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1
                LblDispMns = "FORNECEDOR : " + CodLinner + "  SUPERUS : " + CStr(TblCons("Referencia"))
                DoEvents
                '****************************************************************************************************************
                SQL = " INSERT INTO CadFornecedor(" + Chr(13)
                SQL = SQL + " Codigo," + Chr(13)
                SQL = SQL + " Ativo," + Chr(13)
                SQL = SQL + " Tipo," + Chr(13)
                SQL = SQL + " Simples," + Chr(13)
                SQL = SQL + " TipoPagamento," + Chr(13)
                SQL = SQL + " FisJur," + Chr(13)
                SQL = SQL + " CnpjCpf," + Chr(13)
                SQL = SQL + " IeRg," + Chr(13)
                SQL = SQL + " Caepf," + Chr(13)
                SQL = SQL + " Nome," + Chr(13)
                SQL = SQL + " Razao," + Chr(13)
                SQL = SQL + " Endereco," + Chr(13)
                SQL = SQL + " Numero," + Chr(13)
                SQL = SQL + " Bairro," + Chr(13)
                SQL = SQL + " Cep," + Chr(13)
                SQL = SQL + " CodMunicipio," + Chr(13)
                SQL = SQL + " CodPais," + Chr(13)
                SQL = SQL + " CreditoIcms," + Chr(13)
                SQL = SQL + " CreditoIpi," + Chr(13)
                SQL = SQL + " CreditoPis," + Chr(13)
                SQL = SQL + " CreditoCoFins," + Chr(13)
                SQL = SQL + " CreditoBaseCoFins," + Chr(13)
                SQL = SQL + " CreditoBasePis)" + Chr(13)
                SQL = SQL + " SELECT " + Chr(13)
                SQL = SQL + "  " + MSqlStr(CodLinner) + " AS Codigo," + Chr(13)
                SQL = SQL + "  Ativo," + Chr(13)
                SQL = SQL + "  Tipo," + Chr(13)
                SQL = SQL + "  Simples," + Chr(13)
                SQL = SQL + "  TipoPagamento," + Chr(13)
                SQL = SQL + "  FisJur," + Chr(13)
                SQL = SQL + "  CnpjCpf," + Chr(13)
                SQL = SQL + "  SUBSTR(TRIM(IeRg),1,18)," + Chr(13)
                SQL = SQL + "  Caepf," + Chr(13)
                SQL = SQL + "  SUBSTR(Nome,1,28)," + Chr(13)
                SQL = SQL + "  Razao," + Chr(13)
                SQL = SQL + "  Endereco," + Chr(13)
                SQL = SQL + "  Numero," + Chr(13)
                SQL = SQL + "  Bairro," + Chr(13)
                SQL = SQL + "  NVL(Cep,'00000000')," + Chr(13)
                SQL = SQL + "  CodMunicipio," + Chr(13)
                SQL = SQL + "  CodPais," + Chr(13)
                SQL = SQL + "  CreditoIcms," + Chr(13)
                SQL = SQL + "  CreditoIpi," + Chr(13)
                SQL = SQL + "  CreditoPis," + Chr(13)
                SQL = SQL + "  CreditoCoFins," + Chr(13)
                SQL = SQL + "  CreditoBaseCoFins," + Chr(13)
                SQL = SQL + "  CreditoBasePis" + Chr(13)
                SQL = SQL + "  FROM   " + "T" + UsuarioCodigo + "_SuperusFornecedorTmp" + Chr(13)
                SQL = SQL + "  WHERE  Referencia=" + MSqlStr(TblCons("Referencia")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " SELECT Codigo FROM   CodPessoas" + Chr(13)
                SQL = SQL + " WHERE  Codigo=" + MSqlStr(CodLinner) + Chr(13)
                SQL = SQL + " AND    Tipo='FOR'" + Chr(13)
                Set TblConsCodPessoas = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsCodPessoas.EOF) Then
                    '************************************************************************************************************
                    SQL = " UPDATE CodPessoas SET" + Chr(13)
                    SQL = SQL + " Pessoas=" + MSqlStr(TblCons("Referencia")) + Chr(13)
                    SQL = SQL + " WHERE  Codigo=" + MSqlStr(CodLinner) + Chr(13)
                    SQL = SQL + " AND    Tipo='FOR'" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                Else
                    '************************************************************************************************************
                    SQL = " INSERT INTO CodPessoas(Tipo,Codigo,Pessoas)" + Chr(13)
                    SQL = SQL + " VALUES('FOR'," + MSqlStr(CodLinner) + "," + MSqlStr(TblCons("Referencia")) + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                End If
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
            '********************************************************************************************************************
            LblDispMns.Visible = False
            '********************************************************************************************************************
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-EXCLUINDO CEPs": DoEvents
        '************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_TMP" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-CRIANDO TABELA": DoEvents
        '************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_TMP(CEP VARCHAR(8))" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-CRIANDO INDICES CEPs": DoEvents
        '************************************************************************************************************************
        SQL = "CREATE INDEX I" + "T" + UsuarioCodigo + "_X_TMP ON " + "T" + UsuarioCodigo + "_TMP(CEP)COMPUTE STATISTICS NOLOGGING" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-ANALISANDO NOVOS CEPs": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CADFORNECEDOR SET CEP='00000000' WHERE  TRIM(CEP)IS NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT '99'||REPLACE(F.CODIGO,'-','')AS Codigo,P.CIDADE AS Nome,P.Endereco AS Endereco,P.Bairro AS Bairro,P.Uf AS UF" + Chr(13)
        SQL = SQL + " FROM   CADFORNECEDOR F," + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + "  P" + Chr(13)
        SQL = SQL + " WHERE  F.CEP='00000000'" + Chr(13)
        SQL = SQL + " AND    REPLACE(F.CODIGO,'-','')=P.CODIGO" + Chr(13)
        SQL = SQL + " AND    '99'||REPLACE(F.CODIGO,'-','') IN (" + Chr(13)
        SQL = SQL + "                                           SELECT CEP FROM   (" + Chr(13)
        SQL = SQL + "                                                             SELECT '99'||REPLACE(F.CODIGO,'-','')AS CEP" + Chr(13)
        SQL = SQL + "                                                             FROM   CADFORNECEDOR F," + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + "  P" + Chr(13)
        SQL = SQL + "                                                             WHERE  F.CEP='00000000'" + Chr(13)
        SQL = SQL + "                                                             AND    REPLACE(F.CODIGO,'-','')=P.CODIGO" + Chr(13)
        SQL = SQL + "                                                             MINUS" + Chr(13)
        SQL = SQL + "                                                             SELECT CODIGO FROM   CEP" + Chr(13)
        SQL = SQL + "                                                            ) A" + Chr(13)
        SQL = SQL + "                                          )" + Chr(13)
        SQL = SQL + " ORDER BY F.CODIGO" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************************************************************
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = " SELECT Codigo FROM   CEP WHERE  Codigo=" + MSqlStr(TblCons("Codigo")) + Chr(13)
                Set TblConsCep = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                LblMens.Caption = " FORNECEDORES-NOVOS CEPs:" + TblCons("Codigo"): DoEvents
                '****************************************************************************************************************
                If TblConsCep.EOF Then
                    SQL = " INSERT INTO CEP(Codigo,Nome,Endereco,Bairro,UF,Pais) VALUES(" + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Codigo")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Nome")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Endereco")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Bairro")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("UF")) + "," + Chr(13)
                    SQL = SQL + MSqlStr("1058") + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE CadFornecedor SET CEP=" + MSqlStr(TblCons("Codigo")) + " WHERE  Codigo=" + MSqlStr(PFormat(Mid(TblCons("Codigo"), 3), "#####-#")): AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************************************
                End If
                Set TblConsCep = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_TMP" + Chr(13)
        SQL = SQL + " SELECT CEP FROM   CADFORNECEDOR" + Chr(13)
        SQL = SQL + " MINUS" + Chr(13)
        SQL = SQL + " SELECT CODIGO FROM   CEP" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " FORNECEDORES-INCLUINDO CEPs": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Cep FROM   " + "T" + UsuarioCodigo + "_TMP" + Chr(13)
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                CepPadrao = TblCons("Cep"): VerCepPadrao
                '****************************************************************************************************************
                LblMens.Caption = "CEP : " + CepPadrao + " FORNECEDORES...": DoEvents
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                SQL = " SELECT Codigo FROM   CEP WHERE  Codigo=" + MSqlStr(CepPadrao) + Chr(13)
                Set TblConsCep = AbreTabela.SqlSELECT(SQL)
                If TblConsCep.EOF Then
                    SQL = " SELECT UF FROM   CEP WHERE  SUBSTR(Codigo,1,2)=" + MSqlStr(Mid(CepPadrao, 1, 2)) + Chr(13)
                    Set TblConsCepUF = AbreTabela.SqlSELECT(SQL)
                    If TblConsCepUF.EOF Then
                        UF = EmpresaUF
                    Else
                        UF = TblConsCepUF("UF")
                    End If
                    Set TblConsCepUF = Nothing
                    SQL = "INSERT INTO CEP(Codigo,Nome,UF,Pais) VALUES(" + MSqlStr(CepPadrao) + ",'NÃO CADASTRADO','" + UF + "','1058" + "')" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Termometro.Visible = False
        '************************************************************************************************************************
        SQL = " UPDATE CadFornecedor SET Ativo='X' WHERE  Ativo IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET TipoPagamento='00' WHERE  TipoPagamento IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET FisJur='J' WHERE  FisJur IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CnpjCpf='00.000.000/0000-00' WHERE  CnpjCpf IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET IeRg='ISENTO' WHERE  IeRg IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Nome='SEM NOME' WHERE  Nome IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Razao='SEM NOME' WHERE  Razao IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Endereco='SEM ENDEREÇO'  WHERE  Endereco IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Numero='S/N' WHERE  Numero IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Bairro='CENTRO' WHERE  Bairro IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET Cep='0000000' WHERE  Cep IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoIcms= 'X'  WHERE  CreditoIcms IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoIpi= 'X'  WHERE  CreditoIpi IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoPis= 'X'  WHERE  CreditoPis IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoCoFins='X' WHERE  CreditoCoFins IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoBaseCoFins= 100  WHERE  CreditoBaseCoFins IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadFornecedor SET CreditoBasePis= 100  WHERE  CreditoBasePis IS NULL": AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '********************************************* PRODUTOS *********************************************************************
    '****************************************************************************************************************************
    If ListaCadastral.Selected(8) = True Then
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS GRUPOS-ANALISANDO": DoEvents
        '************************************************************************************************************************
        SuperusProdutoGrupo
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS GRUPOS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoGrupo(Codigo,Nome)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(GRUPO,'00000'))AS Grupo," + Chr(13)
        SQL = SQL + " Nome" + Chr(13)
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_SuperusProdutoGrupoTmp " + Chr(13)
        SQL = SQL + " WHERE  TRIM(TO_CHAR(GRUPO,'00000'))<>'00000'" + Chr(13)
        SQL = SQL + " AND    Not Exists(Select 1 FROM   CadProdutoGrupo WHERE  TRIM(TO_CHAR(T" + UsuarioCodigo + "_SuperusProdutoGrupoTmp.GRUPO,'00000'))=CadProdutoGrupo.Codigo" + Chr(13)
        SQL = SQL + " AND    Codigo<>'00000')" + Chr(13)
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " LPAD(REPLACE(REPLACE(Grupo,'-',''),'.',''),5,'0') AS Codigo," + Chr(13)
        SQL = SQL + " Nome" + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_SuperusProdutoGrupoTmp" + Chr(13)
        '****************************************************************************************************************************
        SQL = SQL + " MINUS" + Chr(13)
        '****************************************************************************************************************************
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Codigo   ," + Chr(13)
        SQL = SQL + " Nome     " + Chr(13)
        SQL = SQL + " FROM  CadProdutoGrupo" + Chr(13)
        '****************************************************************************************************************************
        TermometroII.Min = 0
        TermometroII.Value = 0
        TermometroII.Max = PSqlCount(SQL)
        TermometroII.Visible = True
        '****************************************************************************************************************************
        Set TblConsExist = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If Not (TblConsExist.EOF) Then
            TblConsExist.MoveFirst
            While Not (TblConsExist.EOF)
                '*************************************************************************************************************
                TermometroII.Value = TermometroII.Value + 1
                '*************************************************************************************************************
                SQL = " UPDATE CadProdutoGrupo SET" + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(TblConsExist("Nome")) + " " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsExist("Codigo"))
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                TblConsExist.MoveNext
                '*************************************************************************************************************
            Wend
        End If
        '****************************************************************************************************************************
        Set TblConsExist = Nothing
        '****************************************************************************************************************************
        TermometroII.Visible = False
        '****************************************************************************************************************************
        LblMens.Caption = " PRODUTOS UNIDADES-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_CadProdutoUnidadeIITmp" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            '************************************************************************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_CadProdutoUnidadeIITmp AS " + Chr(13)
            SQL = SQL + " SELECT DISTINCT Unidade,UnidadeNome FROM " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link
            SQL = SQL + " WHERE 1 = 2"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " SELECT COUNT(*)  FROM " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link
            Set TblConsExist = AbreTabela.SqlSELECT(SQL)
            RegsExist = TblConsExist(0)
            Set TblConsExist = Nothing
            '************************************************************************************************************************
           'Termometro.Min = 0
           'Termometro.Value = 0
           'Termometro.Max = RegsExist / 1000
           'Termometro.Visible = True
           ''************************************************************************************************************************
           'For A_Loop = 1 To RegsExist Step 1000
           '    '********************************************************************************************************************
           '    Termometro.Value = Termometro.Value + 1: DoEvents
           '    '********************************************************************************************************************
                SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_CadProdutoUnidadeIITmp" + Chr(13)
                SQL = SQL + " SELECT DISTINCT Unidade,UnidadeNome FROM " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link + Chr(13)
           '    SQL = SQL + " LIMIT 1000 OFFSET " + CStr(A_Loop)
                AbreTabela.SqlSELECT (SQL)
           'Next A_Loop
            '************************************************************************************************************************
           'Termometro.Visible = False
            '************************************************************************************************************************
        Else
           '************************************************************************************************************************
           SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_CadProdutoUnidadeIITmp AS " + Chr(13)
           SQL = SQL + " SELECT DISTINCT Unidade,UnidadeNome FROM " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link
           AbreTabela.SqlSELECT (SQL)
           '************************************************************************************************************************
        End If
        '************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_CadProdutoUnidadeTmp" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_CadProdutoUnidadeTmp AS" + Chr(13)
        SQL = SQL + " SELECT Embalagem AS Codigo,SUBSTR(Descricao,1,30) AS Nome" + Chr(13)
        SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".Embalagem" + Link + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE INDEX IX_CadProdutoUnidadeTmp_1 ON " + "T" + UsuarioCodigo + "_CadProdutoUnidadeTmp(Codigo)COMPUTE STATISTICS NOLOGGING" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO CadProdutoUnidade(" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Nome)" + Chr(13)
        SQL = SQL + " SELECT Codigo,Nome" + Chr(13)
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_CadProdutoUnidadeTmp" + Chr(13)
        SQL = SQL + " WHERE  Codigo IN (" + Chr(13)
        SQL = SQL + "                  SELECT Codigo" + Chr(13)
        SQL = SQL + "                  FROM   " + "T" + UsuarioCodigo + "_CadProdutoUnidadeTmp" + Chr(13)
        SQL = SQL + "                  MINUS" + Chr(13)
        SQL = SQL + "                  SELECT Codigo" + Chr(13)
        SQL = SQL + "                  FROM   CadProdutoUnidade" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Nome" + Chr(13)
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_CadProdutoUnidadeTmp" + Chr(13)
        '****************************************************************************************************************************
        SQL = SQL + " MINUS" + Chr(13)
        '****************************************************************************************************************************
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Codigo   ," + Chr(13)
        SQL = SQL + " Nome      " + Chr(13)
        SQL = SQL + " FROM  CadProdutoUnidade" + Chr(13)
        '****************************************************************************************************************************
        TermometroII.Min = 0
        TermometroII.Value = 0
        TermometroII.Max = PSqlCount(SQL)
        TermometroII.Visible = True
        '****************************************************************************************************************************
        Set TblConsExist = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If Not (TblConsExist.EOF) Then
            TblConsExist.MoveFirst
            While Not (TblConsExist.EOF)
                '*************************************************************************************************************
                TermometroII.Value = TermometroII.Value + 1
                '*************************************************************************************************************
                SQL = " UPDATE CadProdutoUnidade SET" + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(TblConsExist("Nome")) + " " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsExist("Codigo"))
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                TblConsExist.MoveNext
                '*************************************************************************************************************
            Wend
        End If
        '****************************************************************************************************************************
        Set TblConsExist = Nothing
        '****************************************************************************************************************************
        TermometroII.Visible = False
        '****************************************************************************************************************************
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS SETOR-ANALISANDO": DoEvents
        '************************************************************************************************************************
        SuperusProdutoSetor
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS SETOR-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT * FROM   " + "T" + UsuarioCodigo + "_SuperusProdutoSetorTmp " + Chr(13)
        '****************************************************************************************************************************
        TermometroII.Min = 0
        TermometroII.Value = 0
        TermometroII.Max = PSqlCount(SQL)
        TermometroII.Visible = True
        '****************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not TblCons.EOF Then
            TblCons.MoveFirst
            While Not TblCons.EOF
                '*************************************************************************************************************
                TermometroII.Value = TermometroII.Value + 1
                '*************************************************************************************************************
                SQL = "SELECT * FROM   CadProdutoSetor" + Chr(13)
                SQL = SQL + " WHERE  Codigo=" + MSqlStr(TblCons("Setor")) + Chr(13)
                Set TblConsVer = AbreTabela.SqlSELECT(SQL)
                If TblConsVer.EOF Then
                    '************************************************************************************************************
                    SQL = "INSERT INTO CadProdutoSetor(Codigo,Nome) VALUES(" + MSqlStr(TblCons("Setor")) + "," + MSqlStr(TblCons("Nome")) + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                Else
                    '************************************************************************************************************
                    SQL = "UPDATE CadProdutoSetor set Nome=" + MSqlStr(TblCons("Nome")) + " WHERE  Codigo=" + MSqlStr(TblCons("Setor")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                End If
                TblCons.MoveNext
            Wend
        End If
        '****************************************************************************************************************************
        TermometroII.Visible = False
        '****************************************************************************************************************************
       '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        Call Produtos
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS NATREC-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = "DELETE CadProdutoNatRec " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO CadProdutoNatRec" + Chr(13)
        SQL = SQL + "(Empresa," + Chr(13)
        SQL = SQL + "    Codigo," + Chr(13)
        SQL = SQL + "    Produto," + Chr(13)
        SQL = SQL + "    Inicio," + Chr(13)
        SQL = SQL + "    Final," + Chr(13)
        SQL = SQL + "    RegimeApuracao," + Chr(13)
        SQL = SQL + "    CodTipoProduto " + Chr(13)
        SQL = SQL + "   )" + Chr(13)
        SQL = SQL + "    SELECT DISTINCT E.Codigo AS Empresa," + Chr(13)
        SQL = SQL + "           V.Codigo," + Chr(13)
        SQL = SQL + "           P.Codigo AS Produto," + Chr(13)
        SQL = SQL + "           V.Inicio," + Chr(13)
        SQL = SQL + "           V.Final," + Chr(13)
        SQL = SQL + "           V.RegimeApuracao," + Chr(13)
        SQL = SQL + "           V.TipoProduto" + Chr(13)
        SQL = SQL + "    FROM   " + CaminhoSistemaTerceiros + ".VI_SL_ProdutosNatRec" + Link + " V," + Chr(13)
        SQL = SQL + "           VinculoEmpresa E," + Chr(13)
        SQL = SQL + "           CadProduto P" + Chr(13)
        SQL = SQL + "    WHERE  V.Empresa=TO_NUMBER(E.Empresa)" + Chr(13)
        SQL = SQL + "    AND    V.Produto=TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + "    AND    INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS ALIQUOTAS PIS/COFINS": DoEvents
        '************************************************************************************************************************
        SQL = "DELETE CadProdutoAliqPisCofins " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO CadProdutoAliqPisCofins(" + Chr(13)
        SQL = SQL + "  Produto," + Chr(13)
        SQL = SQL + "  Inicio," + Chr(13)
        SQL = SQL + "  Final," + Chr(13)
        SQL = SQL + "  Empresa," + Chr(13)
        SQL = SQL + "  RegimeApuracao," + Chr(13)
        SQL = SQL + "  AliqCreditoPis," + Chr(13)
        SQL = SQL + "  AliqCreditoCofins," + Chr(13)
        SQL = SQL + "  CodTipoProduto)" + Chr(13)
        SQL = SQL + " SELECT DISTINCT" + Chr(13)
        SQL = SQL + "        P.Codigo," + Chr(13)
        SQL = SQL + "        V.Inicio," + Chr(13)
        SQL = SQL + "        V.Final," + Chr(13)
        SQL = SQL + "        E.Codigo AS Empresa," + Chr(13)
        SQL = SQL + "        V.RegimeApuracao," + Chr(13)
        SQL = SQL + "        V.AliqCreditoPis," + Chr(13)
        SQL = SQL + "        V.AliqCreditoCofins," + Chr(13)
        SQL = SQL + "        V.TipoProduto" + Chr(13)
        SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqPisCofins" + Link + " V," + Chr(13)
        SQL = SQL + "       CadProduto P," + Chr(13)
        SQL = SQL + "       VinculoEmpresa E" + Chr(13)
        SQL = SQL + " WHERE  V.Produto=TO_NUMBER(P.Referencia) " + Chr(13)
        SQL = SQL + " AND   INSTR(P.Referencia,'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND    LPAD(E.Empresa,4,'0')=LPAD(V.Empresa,4,'0')" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS ALIQUOTAS ICMS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = "DELETE CadProdutoAliqIcms " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO CadProdutoAliqIcms " + Chr(13)
        SQL = SQL + " SELECT DISTINCT P.Codigo," + Chr(13)
        SQL = SQL + " TO_DATE(V.Inicio,'DD/MM/RRRR')," + Chr(13)
        SQL = SQL + " MAX(V.AliqIcms) " + Chr(13)
        SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqIcms" + Link + " V,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE  V.Produto=TO_NUMBER(P.Referencia) " + Chr(13)
        SQL = SQL + " AND    INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)
        SQL = SQL + " TO_DATE(V.Inicio,'DD/MM/RRRR')" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS SUBST.TRIBUTÁRIA-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProduto SET" + Chr(13)
        SQL = SQL + " Situacao='060'," + Chr(13)
        SQL = SQL + " SituacaoFE='060'" + Chr(13)
        SQL = SQL + " WHERE  Situacao NOT IN ('010','030','060','070','370','110','130','170','210','230','260','270')" + Chr(13)
        SQL = SQL + " AND    Departamento='F'" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS ESPÉCIES-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM   CadProdutoEspecie": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoEspecie(Codigo,Nome) VALUES('0','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        SQL = " UPDATE CadProduto SET Especie='0' WHERE  Especie<>'0'": AbreTabela.SqlSELECT (SQL)
        SQL = " DELETE CadProdutoEspecie WHERE  Codigo<>'0'": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Especie='0' WHERE  Especie IS NULL": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS CLASSES-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM   CadProdutoClasse": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoClasse(Codigo,Nome) VALUES('00000','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        SQL = " UPDATE CadProduto SET Classe='00000' WHERE  Classe<>'00000'": AbreTabela.SqlSELECT (SQL)
        SQL = " DELETE CadProdutoClasse WHERE  Codigo<>'00000'": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Classe='00000'  WHERE  Classe IS NULL": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS GRUPOS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM   CadProdutoGrupo WHERE  Codigo='00000'": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoGrupo(Codigo,Nome) VALUES('00000','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS SETORES-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM   CadProdutoSetor": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoSetor(Codigo,Nome) VALUES('00','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        SQL = " UPDATE CadProduto SET Setor='00' WHERE  Setor IS Null": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS ESPECIFICAÇÕES-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM   CadProdutoEspecificacao": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoEspecificacao(Codigo,Nome) VALUES('000','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        SQL = " UPDATE CadProduto SET Especificacao='000' WHERE  Especificacao<>'000'": AbreTabela.SqlSELECT (SQL)
        SQL = " DELETE CadProdutoEspecificacao WHERE  Codigo<>'000'": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Especificacao='000' WHERE  Especificacao IS NULL": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS REFERENCIAS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM   CadProdutoReferencia": Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then SQL = " INSERT INTO CadProdutoReferencia(Codigo,Nome) VALUES('0','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
        Set TblCons = Nothing
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS ATIVOS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProduto SET Ativo='X' WHERE  Ativo IS NULL": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS CONVERSORES-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProduto SET CompraFator=1 WHERE  NVL(CompraFator,0)<>1": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET ConversorFator=1 WHERE  NVL(ConversorFator,0)<>1": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS EANS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProduto SET Ean='00000000000' WHERE  Ean IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Ean13='00000000000' WHERE  Ean13 IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Dum14='000000000000' WHERE  Dum14 IS NULL": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS DESCRIÇÕES-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProduto SET NomeComplementar=Nome  WHERE  NomeComplementar IS NULL": AbreTabela.SqlSELECT (SQL)
        SQL = " UPDATE CadProduto SET Nome=SUBSTR(NomeComplementar,1,40)WHERE  Nome IS NULL": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS NATREC-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProduto SET NatRec='101' WHERE  NatRec IS NULL": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblMens.Caption = " PRODUTOS VINCULOS-ATUALIZANDO": DoEvents
        '************************************************************************************************************************
        SQL = " UPDATE CadProduto SET Vinculo=Codigo WHERE  NVL(Vinculo,'000000')<>Codigo ": AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    LblMens.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Deseja verificar inconsistências no cadastro?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    Me.Show: DoEvents
    '****************************************************************************************************************************
    If Msg = vbYes Then
        VerificaInconsistencia
    End If
    '****************************************************************************************************************************
    LibUnLock
    '****************************************************************************************************************************
    FraCarga.Visible = True
    FraData.Visible = True
    '****************************************************************************************************************************
    FraCod.Enabled = True
    FraData.Enabled = True
    '****************************************************************************************************************************
    CmdCadastrais.Enabled = True
    CmdLiberar.Enabled = True
    CmdCancel.Enabled = True
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub AjustaCep()
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = 110
        Termometro.Visible = True
        '************************************************************************************************************************
        SQL = " INSERT INTO Cep (Codigo,Nome,ENDereco,Bairro,UF,Pais)" + Chr(13)
        SQL = SQL + " SELECT LPAD(REPLACE(REPLACE(V.codigo,'-',''),'.',''),8,'0')," + Chr(13)
        SQL = SQL + "        TRIM(SUBSTR(V.Cidade,1,45))," + Chr(13)
        SQL = SQL + "        TRIM(SUBSTR(V.ENDereco,1,65))," + Chr(13)
        SQL = SQL + "        TRIM(SUBSTR(V.Bairro,1,130))," + Chr(13)
        SQL = SQL + "        TRIM(SUBSTR(V.Estado,1,2))," + Chr(13)
        SQL = SQL + "        LPAD(V.Codigo_Pais,4,'0')" + Chr(13)
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + " V" + Chr(13)
        SQL = SQL + " WHERE REPLACE(V.Codigo, '-', '') IN (SELECT REPLACE(Codigo, '-', '') FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + Chr(13)
        SQL = SQL + "                   WHERE LENGTH(REPLACE(Codigo, '-', ''))= 8" + Chr(13)
        SQL = SQL + "                   AND REPLACE(Codigo, '-', '') IN (" + Chr(13)
        SQL = SQL + "                                   SELECT Cep FROM CadDestinatario" + Chr(13)
        SQL = SQL + "                                   UNION" + Chr(13)
        SQL = SQL + "                                   SELECT Cep FROM CadFornecedor" + Chr(13)
        SQL = SQL + "                                   UNION" + Chr(13)
        SQL = SQL + "                                   SELECT Cep FROM ContContador" + Chr(13)
        SQL = SQL + "                                   UNION" + Chr(13)
        SQL = SQL + "                                   SELECT Cep FROM CadEmpresa" + Chr(13)
        SQL = SQL + "                                   WHERE Codigo <> '00'" + Chr(13)
        SQL = SQL + "                                 )" + Chr(13)
        SQL = SQL + "                   MINUS" + Chr(13)
        SQL = SQL + "                   SELECT Codigo FROM Cep" + Chr(13)
        SQL = SQL + "                 )"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Termometro.Value = 99
        '****************************************************************************************************************************
        Titulo = Me.Caption
        '****************************************************************************************************************************
        For ALoop = 0 To 99
             '***********************************************************************************************************************
             Me.Caption = Titulo + " SEQUENCIA : " + PFormat(ALoop, "##") + "/99": DoEvents
             '***********************************************************************************************************************
             Termometro.Value = ALoop
             '***********************************************************************************************************************
             SQL = " SELECT" + Chr(13)
             SQL = SQL + " LPAD(REPLACE(REPLACE(Codigo,'-',''),'.',''),8,'0')                        AS Codigo," + Chr(13)
             SQL = SQL + " REPLACE(NVL(TRIM(SUBSTR(NVL(Cidade,' '),1,45)),' '),CHR(39),CHR(180))     AS Nome," + Chr(13)
             SQL = SQL + " REPLACE(NVL(TRIM(SUBSTR(NVL(Endereco,' '),1,65)),' '),CHR(39),CHR(180))   AS Endereco," + Chr(13)
             SQL = SQL + " REPLACE(NVL(TRIM(SUBSTR(NVL(Bairro,' '),1,130)),' '),CHR(39),CHR(180))    AS Bairro," + Chr(13)
             SQL = SQL + " NVL(TRIM(SUBSTR(NVL(Estado,' '),1,2)),' ')                                AS Uf," + Chr(13)
             SQL = SQL + " LPAD(NVL(Codigo_Pais,'0'),4,'0') AS Pais" + Chr(13)
             SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + Chr(13)
             SQL = SQL + " WHERE SUBSTR(LPAD(REPLACE(REPLACE(Codigo,'-',''),'.',''),8,'0') ,7,2) = " + MSqlStr(PFormat(ALoop, "##")) + Chr(13)
             SQL = SQL + " AND  REPLACE(Codigo, '-', '') IN (SELECT REPLACE(Codigo, '-', '') FROM  " + CaminhoSistemaTerceiros + ".Cep" + Link + Chr(13)
             SQL = SQL + "                                   WHERE LENGTH(REPLACE(Codigo, '-', ''))= 8" + Chr(13)
             SQL = SQL + "                                   AND REPLACE(Codigo, '-', '') IN (" + Chr(13)
             SQL = SQL + "                                                                     SELECT Cep FROM CadDestinatario" + Chr(13)
             SQL = SQL + "                                                                     UNION" + Chr(13)
             SQL = SQL + "                                                                     SELECT Cep FROM CadFornecedor" + Chr(13)
             SQL = SQL + "                                                                     UNION" + Chr(13)
             SQL = SQL + "                                                                     SELECT Cep FROM ContContador" + Chr(13)
             SQL = SQL + "                                                                     UNION" + Chr(13)
             SQL = SQL + "                                                                     SELECT Cep FROM CadEmpresa" + Chr(13)
             SQL = SQL + "                                                                     WHERE Codigo <> '00'" + Chr(13)
             SQL = SQL + "                                                                    )" + Chr(13)
             SQL = SQL + "                                   )" + Chr(13)
             '***********************************************************************************************************************
             SQL = SQL + " MINUS" + Chr(13)
             '***********************************************************************************************************************
             SQL = SQL + " SELECT" + Chr(13)
             SQL = SQL + " Codigo   ," + Chr(13)
             SQL = SQL + " NVL(Nome,' ')     ," + Chr(13)
             SQL = SQL + " NVL(Endereco,' ') ," + Chr(13)
             SQL = SQL + " NVL(Bairro,' ')   ," + Chr(13)
             SQL = SQL + " NVL(UF,' ')       ," + Chr(13)
             SQL = SQL + " Pais      " + Chr(13)
             SQL = SQL + " FROM  Cep" + Chr(13)
             SQL = SQL + " WHERE SUBSTR(Codigo,7,2) = " + MSqlStr(PFormat(ALoop, "##")) + Chr(13)
             '***********************************************************************************************************************
             TermometroII.Min = 0
             TermometroII.Value = 0
             TermometroII.Max = PSqlCount(SQL)
             TermometroII.Visible = True
             '***********************************************************************************************************************
             Set TblConsExist = AbreTabela.SqlSELECT(SQL)
             '***********************************************************************************************************************
             If Not (TblConsExist.EOF) Then
                 TblConsExist.MoveFirst
                 While Not (TblConsExist.EOF)
                     '***************************************************************************************************************
                     TermometroII.Value = TermometroII.Value + 1
                     '***************************************************************************************************************
                     SQL = " UPDATE Cep SET" + Chr(13)
                     If MNull(TblConsExist("Nome")) = "" Then
                        SQL = SQL + " Nome = ' '" + "," + Chr(13)
                     Else
                        SQL = SQL + " Nome = " + MSqlStr(TblConsExist("Nome")) + "," + Chr(13)
                     End If
                     If MNull(TblConsExist("Nome")) = "" Then
                        SQL = SQL + " Endereco = ' '" + "," + Chr(13)
                     Else
                        SQL = SQL + " Endereco = '" + TblConsExist("Endereco") + "'" + "," + Chr(13)
                     End If
                     If MNull(TblConsExist("Nome")) = "" Then
                        SQL = SQL + " Bairro = ' '" + "," + Chr(13)
                     Else
                        SQL = SQL + " Bairro = " + MSqlStr(TblConsExist("Bairro")) + "," + Chr(13)
                     End If
                     If MNull(TblConsExist("Nome")) = "" Then
                        SQL = SQL + " UF = ' '" + "," + Chr(13)
                     Else
                        SQL = SQL + " UF = " + MSqlStr(TblConsExist("UF")) + Chr(13)
                     End If
                     SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsExist("Codigo"))
                     AbreTabela.SqlSELECT (SQL)
                     '***************************************************************************************************************
                     TblConsExist.MoveNext
                     '***************************************************************************************************************
                 Wend
             End If
             '***********************************************************************************************************************
             Set TblConsExist = Nothing
             '***********************************************************************************************************************
             TermometroII.Visible = False
             '***********************************************************************************************************************
        Next ALoop
        '****************************************************************************************************************************
        Termometro.Visible = False
        '****************************************************************************************************************************
         Me.Caption = Titulo
        '****************************************************************************************************************************
End Sub
Function BlqTest(ByVal Cadastro As Boolean) As Boolean
    '****************************************************************************************************************************
    ListaBlq.Clear
    '****************************************************************************************************************************
    If Cadastro = True Then
        Codigo = "000"
        SQL = " SELECT * FROM LivOperRxSuperusLib WHERE Codigo = " + MSqlStr("000")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Codigo = TblCons("Codigo")
                Usuario = TblCons("Usuario")
                Empresa = TblCons("Empresa")
                Data = Format(TblCons("Data"), "DD/MM/YYYY")
                Hora = TblCons("Hora")
                If Codigo = "000" Then Sistema = "CADASTRO      "
                ListaBlq.AddItem (Codigo + "-" + Sistema + "INICIADO:" + Data + "-" + Hora + " Empresa " + Empresa + " POR " + Usuario)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    Else
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                EmpresaBase = Left(ListaEmpresa.List(Emp), 2)
                For Cod = 1 To 6
                    If ChkTipo(Cod).Value = 1 Then
                        Codigo = PFormat(Cod, "###")
                        SQL = " SELECT * FROM LivOperRxSuperusLib WHERE Codigo = " + MSqlStr(Codigo)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpresaBase)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons.EOF) Then
                            TblCons.MoveFirst
                            While Not (TblCons.EOF)
                                Codigo = TblCons("Codigo")
                                Usuario = TblCons("Usuario")
                                Empresa = TblCons("Empresa")
                                Data = Format(TblCons("Data"), "DD/MM/YYYY")
                                Hora = TblCons("Hora")
                                If Codigo = "000" Then Sistema = "CADASTRO      "
                                If Codigo = "001" Then Sistema = "ENTRADAS-GEMS "
                                If Codigo = "002" Then Sistema = "FATURAMENTO   "
                                If Codigo = "003" Then Sistema = "VENDA-ECF/SAT "
                                If Codigo = "004" Then Sistema = "MIPS-GEMS     "
                                If Codigo = "005" Then Sistema = "CARTÕES       "
                                If Codigo = "006" Then Sistema = "INVENTÁRIO    "
                                ListaBlq.AddItem (Codigo + "-" + Sistema + "INICIADO:" + Data + "-" + Hora + " Empresa " + Empresa + " POR " + Usuario)
                                TblCons.MoveNext
                            Wend
                        End If
                        '********************************************************************************************************
                        Set TblCons = Nothing
                        '********************************************************************************************************
                    End If
                Next Cod
            End If
        Next Emp
    End If
    '****************************************************************************************************************************
    If ListaBlq.ListCount > 0 Then
        BlqTest = True
        FraBlock.Visible = True
        CmdBlqSair.SetFocus
        Exit Function
    End If
    '****************************************************************************************************************************
    For A = 0 To 9999
         BlqChave(A) = ""
    Next A
    '****************************************************************************************************************************
    If Cadastro = True Then
        Codigo = "000"
        LibLock Codigo, TblWorkEmp("Empresa")
    Else
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                EmpresaBase = Left(ListaEmpresa.List(Emp), 2)
                For Cod = 1 To 6
                    If ChkTipo(Cod).Value = 1 Then
                        Codigo = PFormat(Cod, "###")
                        LibLock Codigo, EmpresaBase
                    End If
                Next Cod
            End If
        Next Emp
    End If
    '****************************************************************************************************************************
    BlqTest = False
    '****************************************************************************************************************************
End Function
Function LibLock(ByVal Codigo As String, ByVal Empresa As String)
    SQL = " SELECT * FROM LivOperRxSuperusLib WHERE Codigo = " + MSqlStr(Codigo)
    If MVal(Empresa) <> 0 Then
       SQL = SQL + "  AND Empresa = " + MSqlStr(Empresa)
    End If
    Set TblConsLibLock = AbreTabela.SqlSELECT(SQL)
    If TblConsLibLock.EOF Then
        LibLock = False
        SQL = " SELECT Usuario FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            SQL = " INSERT INTO LivOperRxSuperusLib (Codigo,Empresa,Usuario,Data,Hora)" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(Codigo) + "," + Chr(13)
            SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)
            SQL = SQL + MSqlStr(UCase(UsuarioOracle)) + "," + Chr(13)
            SQL = SQL + MSqlDat(Date) + "," + Chr(13)
            SQL = SQL + MSqlStr(Left(Time, 5)) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
        '***********************************************************************************************************************
        For A = 0 To 9999
            If BlqChave(A) = "" Then
               BlqChave(A) = Codigo + Empresa
               Exit For
            End If
        Next A
        '***********************************************************************************************************************
    End If
    Set TblConsLibLock = Nothing
End Function
Function LibUnLock()
    '****************************************************************************************************************************
    For A = 0 To 9999
        If BlqChave(A) <> "" Then
            Codigo = Left(BlqChave(A), 3)
            Empresa = Right(BlqChave(A), 2)
            SQL = " DELETE LivOperRxSuperusLib" + Chr(13)
            SQL = SQL + "  WHERE Codigo = " + MSqlStr(Codigo) + Chr(13)
            If MVal(Empresa) <> 0 Then
                SQL = SQL + "  AND Empresa = " + MSqlStr(Empresa)
            End If
            AbreTabela.SqlSELECT (SQL)
            BlqChave(A) = ""
        End If
    Next A
    '****************************************************************************************************************************
End Function
Private Sub AtualizaCepFornecedor()
    '****************************************************************************************************************************
    LblMens.Caption = " AJUSTANDO CEPS FORNECEDORES": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT D.Codigo AS Codigo,REPLACE(M.Codigo,'-','') AS Municipio,D.CEP,TRIM(SUBSTR(M.Nome,1,45)) AS Nome,M.UF" + Chr(13)
    SQL = SQL + " FROM CadFornecedor D," + Chr(13)
    SQL = SQL + "  CadMunicipio M," + Chr(13)
    SQL = SQL + "  Cep C" + Chr(13)
    SQL = SQL + "  WHERE D.Cep=C.Codigo" + Chr(13)
    SQL = SQL + "  AND   NVL(D.Cep,'00000000') <> '00000000'" + Chr(13)
    SQL = SQL + "  AND D.CodMunicipio=REPLACE(M.Codigo,'-','')"
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    Termometro.Min = 1
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    If Not (TblConsCep.EOF) Then
        TblConsCep.MoveFirst
        While Not (TblConsCep.EOF)
                '********************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '********************************************************************************************************************
                CEP = TblConsCep("Cep")
                If MVal(CEP) = 0 Then
                   SQL = " SELECT Codigo FROM CepPadrao" + Chr(13)
                   SQL = SQL + " WHERE Nome = " + MSqlStr(TblConsCep("Nome")) + Chr(13)
                   SQL = SQL + " AND   Uf   = " + MSqlStr(TblConsCep("Uf")) + Chr(13)
                   Set TblCepPadrao = AbreTabela.SqlSELECT(SQL)
                   If Not (TblCepPadrao.EOF) Then
                        CEP = TblCepPadrao("Codigo")
                        CepPadrao = CEP: VerCepPadrao
                        SQL = " UPDATE CadFornecedor SET" + Chr(13)
                        SQL = SQL + " Cep = " + MSqlStr(CEP) + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCep("Codigo"))
                        AbreTabela.SqlSELECT (SQL)
                   Else
                        CEP = "9" + TblConsCep("Municipio")
                        SQL = " SELECT Codigo FROM Cep" + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(CEP)
                        Set TblCepNormal = AbreTabela.SqlSELECT(SQL)
                        If TblCepNormal.EOF Then
                            SQL = " INSERT INTO CEP (Codigo,Nome,Endereco,Bairro,UF,Pais)" + Chr(13)
                            SQL = SQL + " VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(CEP) + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblConsCep("Nome")) + "," + Chr(13)
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblConsCep("Uf")) + "," + Chr(13)
                            SQL = SQL + MSqlStr("1058") + ")" + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                        End If
                        SQL = " UPDATE CadFornecedor SET" + Chr(13)
                        SQL = SQL + " Cep = " + MSqlStr(CEP) + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCep("Codigo"))
                        AbreTabela.SqlSELECT (SQL)
                   End If
                   Set TblCep = Nothing
                End If
                TblConsCep.MoveNext
           Wend
    End If
    Set TblConsCep = Nothing
    Termometro.Visible = False
End Sub
Private Sub AtualizaCepDestinatario()
    '****************************************************************************************************************************
    LblMens.Caption = " AJUSTANDO CEPS Destinatarios": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT D.Codigo AS Codigo,REPLACE(M.Codigo,'-','') AS Municipio,D.CEP,TRIM(SUBSTR(M.Nome,1,45)) AS Nome,M.UF" + Chr(13)
    SQL = SQL + " FROM CadDestinatario D," + Chr(13)
    SQL = SQL + "  CadMunicipio M," + Chr(13)
    SQL = SQL + "  Cep C" + Chr(13)
    SQL = SQL + "  WHERE D.Cep=C.Codigo" + Chr(13)
    SQL = SQL + "  AND   NVL(D.Cep,'00000000') <> '00000000'" + Chr(13)
    SQL = SQL + "  AND D.CodMunicipio=REPLACE(M.Codigo,'-','')"
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    Termometro.Min = 1
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    If Not (TblConsCep.EOF) Then
        TblConsCep.MoveFirst
        While Not (TblConsCep.EOF)
                '********************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '********************************************************************************************************************
                CEP = TblConsCep("Cep")
                If MVal(CEP) = 0 Then
                   SQL = " SELECT Codigo FROM CepPadrao" + Chr(13)
                   SQL = SQL + " WHERE Nome = " + MSqlStr(TblConsCep("Nome")) + Chr(13)
                   SQL = SQL + " AND   Uf   = " + MSqlStr(TblConsCep("Uf")) + Chr(13)
                   Set TblCepPadrao = AbreTabela.SqlSELECT(SQL)
                   If Not (TblCepPadrao.EOF) Then
                        CEP = TblCepPadrao("Codigo")
                        CepPadrao = CEP: VerCepPadrao
                        SQL = " UPDATE CadDestinatario SET" + Chr(13)
                        SQL = SQL + " Cep = " + MSqlStr(CEP) + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCep("Codigo"))
                        AbreTabela.SqlSELECT (SQL)
                   Else
                        CEP = "9" + TblConsCep("Municipio")
                        SQL = " SELECT Codigo FROM Cep" + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(CEP)
                        Set TblCepNormal = AbreTabela.SqlSELECT(SQL)
                        If TblCepNormal.EOF Then
                            SQL = " INSERT INTO CEP (Codigo,Nome,Endereco,Bairro,UF,Pais)" + Chr(13)
                            SQL = SQL + " VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(CEP) + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblConsCep("Nome")) + "," + Chr(13)
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblConsCep("Uf")) + "," + Chr(13)
                            SQL = SQL + MSqlStr("1058") + ")" + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                        End If
                        SQL = " UPDATE CadDestinatario SET" + Chr(13)
                        SQL = SQL + " Cep = " + MSqlStr(CEP) + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsCep("Codigo"))
                        AbreTabela.SqlSELECT (SQL)
                   End If
                   Set TblCep = Nothing
                End If
                TblConsCep.MoveNext
           Wend
    End If
    Set TblConsCep = Nothing
    Termometro.Visible = False
End Sub
'********************************************************************************************************************************
Private Sub GemsAnalise()
    '****************************************************************************************************************************
    SQL = "SELECT G.Registro,G.RegFiscal AS ChaveRegistro,G.Data,G.Documento,G.DocumentoEmitente AS Emitente,F.Nome" + Chr(13)
    SQL = SQL + " FROM EstGems G,CadFornecedor F" + Chr(13)
    SQL = SQL + " WHERE DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   SituacaoDocFiscal= '00'" + Chr(13)
    SQL = SQL + " AND   Registro IN(" + Chr(13)
    SQL = SQL + "                   SELECT Registro FROM EstGems" + Chr(13)
    SQL = SQL + "                   WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                   AND Cfop <> '9999'" + Chr(13)
    SQL = SQL + "                   AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                   MINUS" + Chr(13)
    SQL = SQL + "                   SELECT Registro FROM EstGemsItem" + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    SQL = SQL + " ORDER BY G.Data,G.DOcumento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "SEMPRODUTO.TXT" For Output As #1
        Print #1, "ENTRADAS SEM PRODUTO ..."
        Print #1, "-------------------------"
        Print #1, MCenterSt("REGISTRO", 18);
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 10);
        Print #1, MCenterSt("EMITENTE", 10);
        Print #1, MLeftSt("NOME", 50)
        Print #1,
        While Not (TblCons.EOF)
            Print #1, MCenterSt(TblCons("REGISTRO"), 18);
            Print #1, MCenterSt(TblCons("CHAVEREGISTRO"), 15);
            Print #1, MCenterSt(TblCons("DATA"), 12);
            Print #1, MCenterSt(TblCons("DOCUMENTO"), 10);
            Print #1, MCenterSt(TblCons("EMITENTE"), 10);
            Print #1, MLeftSt(TblCons("NOME"), 50)
            TblCons.MoveNext
        Wend
        Close
        RetVal = Shell("NOTEPAD.EXE " + PastaLinner + "SEMPRODUTO.TXT", vbMaximizedFocus)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Public Function GemsAnaliseFk() As Boolean
    '****************************************************************************************************************************
    If ChkFk.Value = False Then Exit Function
    '****************************************************************************************************************************
    ErroOk = False
    GemsAnaliseFk = False
    Open PastaLinner + "ANALISE.TXT" For Output As #1
    Close #1
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CFOP ENTRADAS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.Cfop,'NULO') As Cfop" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.Cfop,'X') NOT IN (SELECT Codigo FROM LivCfop)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "ENTRADAS COM CFOP INVALIDO"
        Print #1, "--------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CFOP", 10)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumDoc," + Chr(13)
            SQL = SQL + "        E.SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("Cfop"), 10)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        GemsAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST ICMS ENTRADAS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstIcms,'NULO') As CstIcms" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstIcms,'X') NOT IN (SELECT Codigo FROM LivSTributaria)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "ENTRADAS COM CST ICMS INVALIDO"
        Print #1, "------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CSTICMS", 10)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumDoc," + Chr(13)
            SQL = SQL + "        E.SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstIcms"), 10)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        GemsAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST PIS/COFINS ENTRADAS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstPis,'NULO') As CstPis" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstPis,'X') NOT IN (SELECT Codigo FROM LivSTributariaPisCofins)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "ENTRADAS COM CST PIS/COFINS INVALIDO"
        Print #1, "------------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CST PIS/COFINS", 12)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumDoc," + Chr(13)
            SQL = SQL + "        E.SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstPis"), 12)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        GemsAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
       '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST IPI ENTRADAS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstIpi,'NULO') As CstIpi" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstIpi,'X') NOT IN (SELECT Codigo FROM LivSTributariaIpi)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "ENTRADAS COM CST IPI INVALIDO"
        Print #1, "------------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CST IPI", 12)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumDoc," + Chr(13)
            SQL = SQL + "        E.SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstIpi"), 12)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        GemsAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If ErroOk = True Then
        Arq = PastaLinner + "ANALISE.TXT"
        Set Chamada = CreateObject("Wscript.Shell")
        Chamada.Run "Notepad.Exe " + Arq, 1, 1
        Set Chamada = Nothing
    End If
    '****************************************************************************************************************************
End Function
'********************************************************************************************************************************
Private Sub Gems()
    Dim Cpo(199) As String
    Dim CpoDad As String
    Dim CpoMas(199) As String
    Dim CpoTxt(199) As Variant
    Dim CpoOk As Boolean
    Dim ChvRegistro As Integer
    Dim VerEstProc As Integer
    Dim TipoGems As String
    '****************************************************************************************************************************
    Sistema = "Gems"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    If GemsAnaliseFk = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = "SELECT GerarC195 FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    Set TblLivCadEmpresaAux = AbreTabela.SqlSELECT(SQL)
    GerarC195 = MNull(TblLivCadEmpresaAux("GerarC195"))
    Set TblLivCadEmpresaAux = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND EstoqueFiscalOK = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND TipoGems IN ('1','2') " + Chr(13)
    '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
        SQL = SQL + " AND (" + Chr(13)
        For A = 0 To ListaChave.ListCount - 1
            If A = 0 Then
                SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
            Else
                SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
            End If
        Next A
        SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerEstProc = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or ListaChave.ListCount <> 0 Then
'''        SQL = "SELECT COUNT(*) FROM CombVincGems " + Chr(13)
'''        SQL = SQL + " WHERE Registro IN (SELECT Registro FROM EstGems " + Chr(13)
'''        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
'''        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
'''        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
'''        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
'''        SQL = SQL + "                  )"
'''        Set TblConsPosto = AbreTabela.SqlSELECT(SQL)
'''        If TblConsPosto(0) <> 0 Then
'''            '****************************************************************************************************************************
'''            Screen.MousePointer = 0
'''            '****************************************************************************************************************************
'''            Ms = ""
'''            Ms = Ms + "EXISTE(M) " + CStr(TblConsPosto(0)) + " REGISTRO(S) VINCULADO(S)" + Chr(13) + Chr(13)
'''            Ms = Ms + "AO TANQUE QUE SERÁ(ÃO) EXCLUIDO(S)" + Chr(13) + Chr(13)
'''            Ms = Ms + "E DEVERÁ(ÃO) SER(EM) VINCULADO(S)" + Chr(13)
'''            Ms = Ms + "NOVAMENTE ..." + Chr(13) + Chr(13)
'''            Msg = MsgBox(Ms + "DESEJA REALMENTE PROSSEGUIR ???", vbExclamation + vbYesNo, "Atenção!")
'''            If Msg = vbYes Then
'''                SQL = "DELETE  CombVincGems " + Chr(13)
'''                SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
'''                SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
'''                SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
'''                SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
'''                SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
'''                SQL = SQL + "                   )"
'''                AbreTabela.SqlSELECT (SQL)
'''           Else
'''              ImportacaoOk = False
'''              Exit Sub
'''           End If
'''        End If
'''        Set TblConsPosto = Nothing
'''        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        ExcluirGems
        '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Sequence = UCase(UsuarioOracle + ".Seq_EstGems" + EmpresaBase)
    EstGemsSequence (Sequence)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlNum(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   (ValorTotal > " + MSqlNum(0) + " OR SITUADOCFISCAL IN (" + MSqlNum(2) + ", " + MSqlNum(6) + ", " + MSqlNum(8) + ")" + ")" + Chr(13)
    SQL = SQL + " AND   (TipoNotaMov,TipoNota,TRIM(TO_CHAR(ChaveRegistro,'999999999')))" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT SUBSTR(RegFiscal,1,1) AS TipoNotaMov,SUBSTR(RegFiscal,2,1) AS TipoNota,SUBSTR(RegFiscal,3) AS ChaveRegistro FROM EstGems " + Chr(13)
    SQL = SQL + "                                      WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                                      AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                      AND   RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
        SQL = SQL + " AND (" + Chr(13)
        For A = 0 To ListaChave.ListCount - 1
            If A = 0 Then
                SQL = SQL + "      ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
            Else
                SQL = SQL + "      OR ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
            End If
        Next A
        SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    SQL = SQL + " ORDER BY Data,ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
        Termometro.Visible = True
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsViEntradas = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    While Not (TblConsViEntradas.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
100
        '********************************************************************************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
        End If
        If UsuarioBanco = "PG" Then
            SQL = " SELECT NEXTVAL(" + MSqlStr(Sequence) + ") AS Reg"
        End If
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        Registro = EmpresaBase + PFormat(TblEstGems("Reg"), "##############")
        Set TblEstGems = Nothing
        '********************************************************************************************************************
        SQL = "SELECT Registro FROM EstGems"
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        Set TblConsViEntradasTeste = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsViEntradasTeste.EOF) Then
            Set TblConsViEntradasTeste = Nothing
            GoTo 100
        End If
        Set TblConsViEntradasTeste = Nothing
        '************************************************************************************************************************
        '***************************************** SPED *************************************************************************
        '************************************************************************************************************************
        Importacao = PFormat(MNull(TblConsViEntradas("CodDocImp")), "#")
        ImportacaoNumero = Left(MNull(TblConsViEntradas("NumDocImp")), 10)
        ImportacaoDrawBack = MNull(TblConsViEntradas("Num_AcDraw"))
        '************************************************************************************************************************
        IndPgto = MNull(TblConsViEntradas("Ind_Pagto"))
        '************************************************************************************************************************
        ChaveNfe = MNull(TblConsViEntradas("NumeroNotaE"))
        ChaveCte = ""
        If (TblConsViEntradas("CodModFiscal") = "57") Or (TblConsViEntradas("CodModFiscal") = "67") Then
            ChaveCte = MNull(TblConsViEntradas("NumeroNotaE"))
            ChaveNfe = ""
        End If
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        Data = TblConsViEntradas("Data")
        Prazo = "0"
        Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblConsViEntradas("Empresa")), "####"), "Emp"), "##")
        '************************************************************************************************************************
        CfopTrOk = False
        CfopTr = Right(TblConsViEntradas("Cfop"), 3)
        '************************************************************************************************************************
        If CfopTr = "151" Then CfopTrOk = True
        If CfopTr = "152" Then CfopTrOk = True
        If CfopTr = "153" Then CfopTrOk = True
        If CfopTr = "154" Then CfopTrOk = True
        If CfopTr = "408" Then CfopTrOk = True
        If CfopTr = "409" Then CfopTrOk = True
        If CfopTr = "552" Then CfopTrOk = True
        If CfopTr = "557" Then CfopTrOk = True
        '************************************************************************************************************************
        If CfopTrOk = False Then
            TipoGems = "1"
            EmpresaEntrada = PFormat(VinculoEmpresa(PFormat(CStr(TblConsViEntradas("Empresa")), "####"), "Emp"), "##")
            EmpresaSaida = ""
        Else
            TipoGems = "2"
            EmpresaEntrada = PFormat(VinculoEmpresa(PFormat(CStr(TblConsViEntradas("Empresa")), "####"), "Emp"), "##")
            '********************************************************************************************************************
            SQL = " SELECT E.Codigo FROM CadEmpresa E,CadFornecedor F, CodPessoas P " + Chr(13)
            SQL = SQL + " WHERE E.Cnpj = F.CnpjCpf" + Chr(13)
            SQL = SQL + " AND   E.Codigo <> '00'" + Chr(13)
            SQL = SQL + " AND   P.Codigo = F.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Pessoas = " + MSqlStr(TblConsViEntradas("Fornecedor"))
            SQL = SQL + " AND   P.Tipo = " + MSqlStr("FOR") + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Me.Hide
                MsgBox "NÃO CADASTRADO FORNECEDOR " + Chr(13) + Chr(13) + "     CÓDIGO : " + CStr(TblConsViEntradas("Fornecedor")) + " COMO LOJA" + Chr(13) + Chr(13) + "CFOP TRANSFERENCIA : " + TblConsViEntradas("Cfop") + Chr(13) + Chr(13) + "    CHAVE REGISTRO:" + CStr(TblConsViEntradas("ChaveRegistro")) + Chr(13) + Chr(13) + " DOCUMENTO:" + TblConsViEntradas("NumDoc") + " " + Format(TblConsViEntradas("Data"), "DD/MM/YY"), vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                ImportacaoCancelada = True: Exit Sub
                GoTo 1000
            End If
            '********************************************************************************************************************
            EmpresaSaida = TblCons(0)
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        Locais = "00000"
        Pedido = ""
        ConferidoOk = "X"
        UsuarioCadastro = UsuarioOracle
        EtiquetaOk = "X"
        EstoqueOk = "X"
        EstoqueFiscalOk = ""
        PagarOk = "X"
        ReceberOk = "X"
        '************************************************************************************************************************
        '***************************************** CONTABIL 2 *******************************************************************
        '************************************************************************************************************************
        Documento = PFormat(TblConsViEntradas("NumDoc"), "999######")
        DocumentoSerie = MNull(TblConsViEntradas("SerieDoc"))
        DocumentoEspecie = Vinculo_ModeloFiscal(MNull(TblConsViEntradas("CodModFiscal")))
        If DocumentoEspecie = "" Then DocumentoEspecie = "NF"
        DocumentoData = TblConsViEntradas("DataEmissao")
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CodPessoas" + Chr(13)
        SQL = SQL + " WHERE Tipo = " + MSqlStr("FOR") + Chr(13)
        SQL = SQL + " AND   Pessoas = " + MSqlNum(TblConsViEntradas("Fornecedor")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox " Fornecedor não importado: " + MSqlNum(TblConsViEntradas("Fornecedor")) + "! Importe Dados Cadastrais!", vbExclamation, "Atenção ..."
            ImportacaoCancelada = True: Exit Sub
        Else
            DocumentoEmitente = TblCons("Codigo")
        End If
        '************************************************************************************************************************
        SQL = " SELECT CnpjCpf,Simples FROM CadFornecedor" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(DocumentoEmitente)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            DocumentoCnpjCpf = TblCons("CnpjCpf")
            DocumentoEmitenteSimples = MNull(TblCons("Simples"))
        Else
            If TipoGems = "1" Then
                Me.Hide
                MsgBox "NÃO CADASTRADO FORNECEDOR " + Chr(13) + Chr(13) + "     CÓDIGO : " + CStr(TblConsViEntradas("Fornecedor")) + Chr(13) + Chr(13) + "    CHAVE REGISTRO:" + CStr(TblConsViEntradas("ChaveRegistro")) + Chr(13) + Chr(13) + " DOCUMENTO:" + TblConsViEntradas("NumDoc") + " " + Format(TblConsViEntradas("Data"), "DD/MM/YY"), vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                ImportacaoCancelada = True: Exit Sub
                GoTo 1000
            End If
            DocumentoCnpjCpf = 0
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        TipoMovimento = PFormat(TblConsViEntradas("TipoMovimentacao"), "###")
        TipoMovimentoPg = TipoMovimento
        CF = "0000000"
        Cfop = PFormat(MNull(TblConsViEntradas("Cfop")), "{####}")
        Ipi = MVal(TblConsViEntradas("ValorIpi"))
        Icms = MVal(TblConsViEntradas("ValorIcms"))
        IcmsDevido = MVal(TblConsViEntradas("ValorIcmsDevido"))
        '************************************************************************************************************************
        If IsNull(TblConsViEntradas("TipoNota")) Then
            MsgBox "Nota não importada numero " + TblConsViEntradas("NumDoc") + "!" + Chr(13) + "A mesma consta sem tipo da nota revise e importe novamente. ", vbExclamation, "Atenção ..."
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
        End If
        '************************************************************************************************************************
        SQL = " SELECT SUM(ValorIcmsSt),MAX(Class_Servico) FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   Data = " + MSqlDat(TblConsViEntradas("Data")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        IcmsSt = TblCons(0)
        CodServico = MNull(TblCons(1))
        Set TblCons = Nothing
        '************************************************************************************************************************
        SegFrete = MVal(TblConsViEntradas("ValorSeguro")) + MVal(TblConsViEntradas("ValorFrete"))
        DespAces = MVal(TblConsViEntradas("DespesasAcessoriasValor")) + MVal(TblConsViEntradas("DespAces"))
        DespDiversas = 0
        Desconto = MVal(TblConsViEntradas("Desconto"))
        DescontoProduto = 0
        PautaFiscal = MVal(TblConsViEntradas("ValorPautaFiscal"))
        AReceber = 0
        BaseIpi = MVal(TblConsViEntradas("BaseIpi"))
        BaseIcms = MVal(TblConsViEntradas("BaseIcms"))
        ValorContabil = MVal(TblConsViEntradas("ValorTotal"))
        ValorTotal = MVal(TblConsViEntradas("ValorTotal"))
        TransfSaldoIcms = MVal(PFormat(TblConsViEntradas("TransfSaldoIcms"), "9999999999#,####"))
        SituacaoDocFiscal = PFormat(TblConsViEntradas("SituaDocFiscal"), "##")
        SituaDocFiscal = ""
        If Not IsNull(PFormat(TblConsViEntradas("SituaDocFiscal"), "##")) Then
            If MVal(TblConsViEntradas("SituaDocFiscal")) = 6 Then
                SituaDocFiscal = " COMPLEMENTAR"
            End If
        End If
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + TblConsViEntradas("TipoNotaMov") + TblConsViEntradas("TipoNota") + PFormat(TblConsViEntradas("ChaveRegistro"), "#########") + SituaDocFiscal
        '************************************************************************************************************************
        ObsFiscal = ""
        If GerarC195 = "X" Then
            SQL = " SELECT SUM(ValorIcmsSt) AS ValorIcmsSt,SUM(Ipi) AS ValorIpi FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + Chr(13)
            SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro"))
            SQL = SQL + " AND   Data = " + MSqlDat(TblConsViEntradas("Data")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            ValorIcmsSt = TblCons("ValorIcmsSt")
            ValorIpi = TblCons("ValorIpi")
            Set TblCons = Nothing
            If ValorIcmsSt <> 0 Then
                ObsFiscal = ObsFiscal + "VALOR DO ST - R$ " + Trim(MFormat(ValorIcmsSt, "99999999#,##"))
            End If
            If ValorIpi <> 0 Then
                ObsFiscal = ObsFiscal + " VALOR DO IPI - R$ " + Trim(MFormat(ValorIpi, "99999999#,##"))
            End If
            Set TblCons = Nothing
            ObsFiscal = Trim(ObsFiscal)
        Else
            '********************************************************************************************************************
            ObsFiscal = ""
            SQL = " SELECT ObsFiscal FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_OBS_FISCAL" + Link + Chr(13)
            SQL = SQL + " WHERE NumeroNota = " + MSqlStr(TblConsViEntradas("NumDoc")) + Chr(13)
            SQL = SQL + " AND ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro")) + Chr(13)
            SQL = SQL + " AND Data = " + MSqlDat(TblConsViEntradas("Data")) + Chr(13)
            SQL = SQL + " AND ObsFiscal IS NOT NULL " + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                ObsFiscal = Left(MNull(TblCons("ObsFiscal")), 150)
            End If
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        INFComplementar = Left(MNull(TblConsViEntradas("InfComplementar")), 150)
        ContabilCalcular = ""
        ProprioTerceiros = ""
        'U -> Produtor Rural, Z -> Devolução, Para notas de faturamento com efeito de entrada  ,D -> Retorno de devolução
        If TblConsViEntradas("TipoNota") = "U" Or TblConsViEntradas("TipoNota") = "Z" Or TblConsViEntradas("TipoNota") = "D" Then
            ProprioTerceiros = "P"
        Else
            ProprioTerceiros = "T"
        End If
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        FreteItem = ""
        FreteNota = ""
        AliquotaFrete = MVal(TblConsViEntradas("AliquotaFrete"))
        DespAcesItem = ""
        DespAcesAliquota = 0
        DescontoItem = ""
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        Aplicacao = ""
        CCustoRat = "00000"
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        PagarCalcular = ""
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        FiscaisCalcular = ""
        '************************************************************************************************************************
        '***************************************** GUIAS ************************************************************************
        '************************************************************************************************************************
        GeraGuias
        '************************************************************************************************************************
        '************************************************************************************************************************
        NaoIncideDescBcIcms = TblConsViEntradas("NaoIncideDescBcIcms")
        '************************************************************************************************************************
        RegFiscal = TblConsViEntradas("TipoNotaMov") + TblConsViEntradas("TipoNota") + PFormat(TblConsViEntradas("ChaveRegistro"), "########")
        '************************************************************************************************************************
        '***************************************** PIS COFINS RETIDO ************************************************************
        '************************************************************************************************************************
        PisRetFonte = TblConsViEntradas("PisRetido")
        CofinsRetFonte = TblConsViEntradas("CofinsRetido")
        '************************************************************************************************************************
        SQL = " SELECT Empresa, Documento, DocumentoData, DocumentoEspecie, TipoMovimento, Data FROM EstGems" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
        SQL = SQL + " AND TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
        SQL = SQL + " AND TipoGems = " + MSqlStr(TipoGems) + Chr(13)
        SQL = SQL + " AND Documento = " + MSqlStr(Trim(Documento)) + Chr(13)
        SQL = SQL + " AND DocumentoData = " + MSqlDat(DocumentoData) + Chr(13)
        SQL = SQL + " AND DocumentoEspecie = " + MSqlStr(DocumentoEspecie) + Chr(13)
        SQL = SQL + " AND DocumentoEmitente = " + MSqlStr(DocumentoEmitente) + Chr(13)
        SQL = SQL + " AND DocumentoSerie = " + MSqlStr(DocumentoSerie) + Chr(13)
        SQL = SQL + " AND Cfop <> '9999'" + Chr(13)
        Set TblCons1 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons1.EOF) Then
            MsgBox "Nota Não Importada!" + Chr(13) + "Empresa: " + CStr(Empresa) + Chr(13) + "Nota: " + CStr(Trim(Documento)) + Chr(13) + "Data Emissão: " + CStr(DocumentoData) + Chr(13) + "Data Lançamento: " + CStr(TblCons1("Data")) + Chr(13) + "Serie: " + CStr(DocumentoSerie) + Chr(13) + "Fornecedor: " + CStr(DocumentoEmitente) + Chr(13) + "Já Existe o Registro ... Verifique!", vbExclamation, "Atenção ..."
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
        End If
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr(Cfop)
        Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
        If TblConsCfop.EOF Then
            If Cfop = "" Then Cfop = "EM BRANCO "
            Me.Hide
            Screen.MousePointer = 0
            MsgBox "NÃO CADASTRADO CFOP: " + Cfop + Chr(13) + "Nota: " + CStr(Trim(Documento)) + Chr(13) + "Data Emissão: " + CStr(DocumentoData), vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
            Set TblConsCfop = Nothing
        End If
        Set TblConsCfop = Nothing
        '************************************************************************************************************************
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "################"
        '************************************************************************************************************************
        '***************************************** SPED *************************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Importacao": CpoTxt(NCpo) = Importacao: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ImportacaoNumero": CpoTxt(NCpo) = ImportacaoNumero: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "ImportacaoDrawBack": CpoTxt(NCpo) = ImportacaoDrawBack: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "IndPgto": CpoTxt(NCpo) = IndPgto: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ChaveNFE": CpoTxt(NCpo) = ChaveNfe: CpoMas(NCpo) = "A44"
        NCpo = NCpo + 1: Cpo(NCpo) = "ChaveCte": CpoTxt(NCpo) = ChaveCte: CpoMas(NCpo) = "A44"
        NCpo = NCpo + 1: Cpo(NCpo) = "SituacaoDocFiscal": CpoTxt(NCpo) = SituacaoDocFiscal: CpoMas(NCpo) = "##"
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A1024"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = Locais: CpoMas(NCpo) = "#####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "A329"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "EtiquetaOk": CpoTxt(NCpo) = EtiquetaOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueFiscalOk": CpoTxt(NCpo) = EstoqueFiscalOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarOk": CpoTxt(NCpo) = PagarOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = ReceberOk: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** CONTABIL 2 *******************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Documento: CpoMas(NCpo) = "999######": DocPos = NCpo
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoCnpjCpf": CpoTxt(NCpo) = DocumentoCnpjCpf: CpoMas(NCpo) = "A18"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimentoPg": CpoTxt(NCpo) = TipoMovimentoPg: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = CF: CpoMas(NCpo) = "#######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Round(Icms, 2): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevido": CpoTxt(NCpo) = Round(IcmsDevido, 2): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = DespAces: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespDiversas": CpoTxt(NCpo) = DespDiversas: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoProduto": CpoTxt(NCpo) = DescontoProduto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "PautaFiscal": CpoTxt(NCpo) = PautaFiscal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "AReceber": CpoTxt(NCpo) = AReceber: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BasePis": CpoTxt(NCpo) = MVal(TblConsViEntradas("BasePis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorPis": CpoTxt(NCpo) = MVal(TblConsViEntradas("ValorPis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseCofins": CpoTxt(NCpo) = MVal(TblConsViEntradas("BaseCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorCofins": CpoTxt(NCpo) = MVal(TblConsViEntradas("ValorCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TransfSaldoIcms": CpoTxt(NCpo) = TransfSaldoIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = MChrDos(Observacao): CpoMas(NCpo) = "A255"
        If GerarC195 = "X" Then
            NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoFiscal": CpoTxt(NCpo) = ObsFiscal: CpoMas(NCpo) = "A255"
        Else
            NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoFiscal": CpoTxt(NCpo) = MChrDos(ObsFiscal): CpoMas(NCpo) = "A255"
        End If
        NCpo = NCpo + 1: Cpo(NCpo) = "INFComplementar": CpoTxt(NCpo) = MChrDos(INFComplementar): CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = ContabilCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ProprioTerceiros": CpoTxt(NCpo) = ProprioTerceiros: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteNota": CpoTxt(NCpo) = FreteNota: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesItem": CpoTxt(NCpo) = DespAcesItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesAliquota": CpoTxt(NCpo) = DespAcesAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        NCpo = NCpo + 1: Cpo(NCpo) = "CCustoRat": CpoTxt(NCpo) = CCustoRat: CpoMas(NCpo) = "#####"
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarCalcular": CpoTxt(NCpo) = PagarCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = FiscaisCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Gare": CpoTxt(NCpo) = Gare: CpoMas(NCpo) = "A25"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareAutenticacao": CpoTxt(NCpo) = GareAutenticacao: CpoMas(NCpo) = "A25"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareCodReceita": CpoTxt(NCpo) = GareCodReceita: CpoMas(NCpo) = "A5"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareData": CpoTxt(NCpo) = GareData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareNaoCalc": CpoTxt(NCpo) = GareNaoCalc: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareObservacao": CpoTxt(NCpo) = GareObservacao: CpoMas(NCpo) = "A50"
        NCpo = NCpo + 1: Cpo(NCpo) = "GarePagamento": CpoTxt(NCpo) = GarePagamento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareReferencia": CpoTxt(NCpo) = GareReferencia: CpoMas(NCpo) = "A6"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareValor": CpoTxt(NCpo) = GareValor: CpoMas(NCpo) = "999999999999#.##"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Gnre": CpoTxt(NCpo) = Gnre: CpoMas(NCpo) = "A25"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreAutenticacao": CpoTxt(NCpo) = GnreAutenticacao: CpoMas(NCpo) = "A25"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreCodReceita": CpoTxt(NCpo) = GnreCodReceita: CpoMas(NCpo) = "A5"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreData": CpoTxt(NCpo) = GnreData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreNaoCalc": CpoTxt(NCpo) = GnreNaoCalc: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreObservacao": CpoTxt(NCpo) = GnreObservacao: CpoMas(NCpo) = "A50"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnrePagamento": CpoTxt(NCpo) = GnrePagamento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreReferencia": CpoTxt(NCpo) = GnreReferencia: CpoMas(NCpo) = "A6"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreValor": CpoTxt(NCpo) = GnreValor: CpoMas(NCpo) = "999999999999#.##"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcp": CpoTxt(NCpo) = GuiaFcp: CpoMas(NCpo) = "A25"
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcpAutenticacao": CpoTxt(NCpo) = GuiaFcpAutenticacao: CpoMas(NCpo) = "A25"
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcpCodReceita": CpoTxt(NCpo) = GuiaFcpCodReceita: CpoMas(NCpo) = "A5"
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcpData": CpoTxt(NCpo) = GuiaFcpData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcpObservacao": CpoTxt(NCpo) = GuiaFcpObservacao: CpoMas(NCpo) = "A50"
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcpPagamento": CpoTxt(NCpo) = GuiaFcpPagamento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcpReferencia": CpoTxt(NCpo) = GuiaFcpReferencia: CpoMas(NCpo) = "A6"
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcpSt": CpoTxt(NCpo) = GuiaFcpSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcpStData": CpoTxt(NCpo) = GuiaFcpStData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GuiaFcpValor": CpoTxt(NCpo) = GuiaFcpValor: CpoMas(NCpo) = "999999999999#.##"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "NaoIncideDescBcIcms": CpoTxt(NCpo) = NaoIncideDescBcIcms: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "PisRetFonte": CpoTxt(NCpo) = PisRetFonte: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "CofinsRetFonte": CpoTxt(NCpo) = CofinsRetFonte: CpoMas(NCpo) = "999999999999#.##"
        '************************************************************************************************************************
        IncidePisCofins = TblConsViEntradas("IncidePisCofins")
        If IncidePisCofins = "S" Then IncidePisCofins = "X" Else IncidePisCofins = ""
        NCpo = NCpo + 1: Cpo(NCpo) = "IncidePisCofins": CpoTxt(NCpo) = IncidePisCofins: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "CodServico": CpoTxt(NCpo) = CodServico: CpoMas(NCpo) = "A10"
        '************************************************************************************************************************
        SQL = "INSERT INTO EstGems(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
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
        '************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " SUM(CustoNotaTotal)" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   TipoNota =  " + MSqlStr(TblConsViEntradas("TipoNota")) + Chr(13)
        SQL = SQL + " AND   TipoNotaMov =  " + MSqlStr(TblConsViEntradas("TipoNotaMov"))
        SQL = SQL + " AND   Data = " + MSqlDat(TblConsViEntradas("Data")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) > 0 Then
            PerSegFrete = SegFrete / TblCons(0)
        Else
            PerSegFrete = 0
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        '***************************************** DESCONTOS ********************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGemsDesc (Registro,TipoMovimento,Valor,TipoRetencao)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(Registro) + ","
        SQL = SQL + " TRIM(TO_CHAR(TipoMovimentacao,'000'))" + "," + Chr(13)
        SQL = SQL + " Valor,TipoRetencao" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_RETENCOES" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ITENS ************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsItem (" + Chr(13)
        SQL = SQL + "               Registro," + Chr(13)
        SQL = SQL + "               Produto," + Chr(13)
        SQL = SQL + "               Quantidade," + Chr(13)
        SQL = SQL + "               Unitario," + Chr(13)
        SQL = SQL + "               Unidade," + Chr(13)
        SQL = SQL + "               Ipi," + Chr(13)
        SQL = SQL + "               Icms," + Chr(13)
        SQL = SQL + "               Icms_Simples," + Chr(13)
        SQL = SQL + "               SegFrete," + Chr(13)
        SQL = SQL + "               Desconto," + Chr(13)
        SQL = SQL + "               BaseIpi," + Chr(13)
        SQL = SQL + "               BaseIcms," + Chr(13)
        SQL = SQL + "               BaseIcms_Simples," + Chr(13)
        SQL = SQL + "               ValorIcms," + Chr(13)
        SQL = SQL + "               ValorIcms_Simples," + Chr(13)
        SQL = SQL + "               Reducao," + Chr(13)
        SQL = SQL + "               Custo," + Chr(13)
        SQL = SQL + "               Etiqueta," + Chr(13)
        SQL = SQL + "               Estoque," + Chr(13)
        SQL = SQL + "               DespAces," + Chr(13)
        SQL = SQL + "               DespAcesNT," + Chr(13)
        SQL = SQL + "               Embalagem," + Chr(13)
        SQL = SQL + "               Sequencia," + Chr(13)
        SQL = SQL + "               Total," + Chr(13)
        SQL = SQL + "               DescontoRat," + Chr(13)
        SQL = SQL + "               DescontOper," + Chr(13)
        SQL = SQL + "               PisBase," + Chr(13)
        SQL = SQL + "               Pis," + Chr(13)
        SQL = SQL + "               CofinsBase," + Chr(13)
        SQL = SQL + "               Cofins," + Chr(13)
        SQL = SQL + "               Decreto," + Chr(13)
        SQL = SQL + "               Cfop," + Chr(13)
        SQL = SQL + "               Cst," + Chr(13)
        SQL = SQL + "               BaseSt," + Chr(13)
        SQL = SQL + "               ValorSt," + Chr(13)
        SQL = SQL + "               BaseIcmsSt," + Chr(13)
        SQL = SQL + "               ValorIcmsSt," + Chr(13)
        SQL = SQL + "               CstPis," + Chr(13)
        SQL = SQL + "               CstCofins," + Chr(13)
        SQL = SQL + "               CstIpi," + Chr(13)
        SQL = SQL + "               AliquotaPis," + Chr(13)
        SQL = SQL + "               AliquotaCofins," + Chr(13)
        'STNAODESTACADO
        SQL = SQL + "               ValorSTNaoDestacado," + Chr(13)
        SQL = SQL + "               Vl_Bc_Icms," + Chr(13)
        SQL = SQL + "               Aliq_Icms," + Chr(13)
        SQL = SQL + "               BaseIcmsStRec," + Chr(13)
        SQL = SQL + "               IcmsStRec," + Chr(13)
        SQL = SQL + "               CatIcmsSt," + Chr(13)
        'DIFAL
        SQL = SQL + "               IcmsDest ," + Chr(13)
        SQL = SQL + "               IcmsRemet ," + Chr(13)
        SQL = SQL + "               Fecp ," + Chr(13)
        SQL = SQL + "               FecpSt ," + Chr(13)
        SQL = SQL + "               ValorIcmsDifal ," + Chr(13)
        SQL = SQL + "               AliqSaida ," + Chr(13)
        SQL = SQL + "               AliqEntrada ," + Chr(13)
        'FEM
        SQL = SQL + "               FemBase ," + Chr(13)
        SQL = SQL + "               FemAliquota ," + Chr(13)
        SQL = SQL + "               Fem ," + Chr(13)
        'DESONERAÇÃO
        SQL = SQL + "               IcmsDeson ," + Chr(13)
        SQL = SQL + "               MotivoIcmsDeson ," + Chr(13)
        SQL = SQL + "               CodBeneficio ," + Chr(13)
        'REGIMEARTIGO6EPTA
        SQL = SQL + "               RegimeArtigo6Epta" + Chr(13)                                                                                       'RegimeArtigo6Epta
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                                                            'Registro
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                                                                                   'Produto
        SQL = SQL + " SUM(V.Quantidade)," + Chr(13)                                                                                                    'Quantidade
        SQL = SQL + "  ROUND(SUM(V.CustoNotaTotal)/SUM(V.Quantidade),4)," + Chr(13)                                                                    'Unitario
        SQL = SQL + " MAX(V.Unidade)," + Chr(13)                                                                                                             'Unidade
        SQL = SQL + " SUM(V.Ipi)," + Chr(13)                                                                                                           'Ipi
        If DocumentoEmitenteSimples = "S" And (EmpresaUF = "RO" Or EmpresaUF = "SP" Or EmpresaUF = "PE") Then
           SQL = SQL + " 0," + Chr(13)                                                                                                                 'Icms
           SQL = SQL + " MAX(V.Icms)," + Chr(13)                                                                                                       'Icms_Simples
        Else
           SQL = SQL + " MAX(V.Icms)," + Chr(13)
           SQL = SQL + " 0," + Chr(13)
        End If
        SQL = SQL + " SUM(V.CustoNotaTotal)*" + MSqlNum(PerSegFrete) + "," + Chr(13)                                                                   'SegFrete
        SQL = SQL + " SUM(V.DescontoItem)," + Chr(13)                                                                                                  'Desconto
        SQL = SQL + " SUM(V.BaseIpi)," + Chr(13)                                                                                                       'BaseIpi
        If DocumentoEmitenteSimples = "S" And (EmpresaUF = "RO" Or EmpresaUF = "SP" Or EmpresaUF = "PE") Then
           SQL = SQL + " 0," + Chr(13)                                                                                                                 'BaseIcms
           SQL = SQL + " SUM(V.BaseIcms)," + Chr(13)                                                                                                   'BaseIcms_Simples
           SQL = SQL + " 0," + Chr(13)                                                                                                                 'ValorIcms
           SQL = SQL + " SUM(V.ValorIcms)," + Chr(13)                                                                                                  'ValorIcms_Simples
        Else
           SQL = SQL + " SUM(V.BaseIcms)," + Chr(13)
           SQL = SQL + " 0," + Chr(13)
           SQL = SQL + " SUM(V.ValorIcms)," + Chr(13)
           SQL = SQL + " 0," + Chr(13)
        End If
        SQL = SQL + " MAX(V.Reducao)," + Chr(13)                                                                                                       'Reducao
        SQL = SQL + " ROUND(SUM(V.Custo*V.Quantidade)/SUM(V.Quantidade),4)," + Chr(13)                                                                 'Custo
        SQL = SQL + " MAX(V.Etiqueta)," + Chr(13)                                                                                                      'Etiqueta
        SQL = SQL + " MAX(V.Estoque)," + Chr(13)                                                                                                       'Estoque
        SQL = SQL + " SUM(V.DespAces)," + Chr(13)                                                                                                      'DespAces
        SQL = SQL + " SUM(NVL(V.DespAcesNaoTrib,0))," + Chr(13)                                                                                        'DespAcesNt
        SQL = SQL + " SUM(V.Embalagem)/SUM(V.Quantidade)," + Chr(13)                                                                                   'Embalagem
        SQL = SQL + " MAX(V.Sequencia)," + Chr(13)                                                                                                     'Sequencia
        SQL = SQL + " SUM(V.CustoNotaTotal)," + Chr(13)                                                                                                'Total
        '*************************************************************************************************************************
        SQL = SQL + " MAX(V.DescontoRat)," + Chr(13)                                                                                                   'DescontoRat
        SQL = SQL + " MAX(V.DescontOper)," + Chr(13)                                                                                                   'DescontoPer
        SQL = SQL + " SUM(V.PisBase)," + Chr(13)                                                                                                       'PisBase
        SQL = SQL + " SUM(V.Pis)," + Chr(13)                                                                                                           'Pis
        SQL = SQL + " SUM(V.CofinsBase)," + Chr(13)                                                                                                    'CofinsBase
        SQL = SQL + " SUM(V.Cofins)," + Chr(13)                                                                                                        'Cofins
        SQL = SQL + " NULL," + Chr(13)                                                                                                                 'Decreto
        SQL = SQL + " REPLACE(V.Cfop,'.','')" + "," + Chr(13)                                                                                          'Cfop
        SQL = SQL + " V.CstIcms" + "," + Chr(13)                                                                                                       'Cst
        SQL = SQL + " 0," + Chr(13)                                                                                                                    'BaseSt
        SQL = SQL + " 0," + Chr(13)                                                                                                                    'ValorSt
        SQL = SQL + " SUM(V.BaseIcmsSt)," + Chr(13)                                                                                                    'BaseIcmsSt
        SQL = SQL + " SUM(V.ValorIcmsSt)," + Chr(13)                                                                                                   'ValorIcmsSt
        SQL = SQL + " V.CstPis," + Chr(13)                                                                                                             'CstPis
        SQL = SQL + " V.CstCofins," + Chr(13)                                                                                                          'CstCofins
        SQL = SQL + " V.CstIpi," + Chr(13)                                                                                                             'CstIpi
        SQL = SQL + " V.AliqPis," + Chr(13)                                                                                                            'AliquotaPis
        SQL = SQL + " V.AliqCofins," + Chr(13)                                                                                                         'AliquotaCofins
        'STNAODESTACADO
        SQL = SQL + " SUM(V.ValorSTNaoDestacado)," + Chr(13)                                                                                           'Valor St Nao Destacado
        SQL = SQL + " SUM(V.BaseIcmsStNaoDestacado)," + Chr(13)                                                                                        'Vl_Bc_Icms
        SQL = SQL + " MAX(V.AliqEfetivaST)," + Chr(13)                                                                                                 'Aliq_Icms
        
        SQL = SQL + " SUM(V.BaseIcmsStRec)," + Chr(13)                                                                                                 'BaseIcmsStRec
        SQL = SQL + " SUM(V.IcmsStRec)," + Chr(13)                                                                                                     'IcmsStRec
        SQL = SQL + " MAX(V.CatIcmsSt)," + Chr(13)                                                                                                     'CatIcmsSt
        'DIFAL
        SQL = SQL + " SUM(V.Valor_Icms_Destino)," + Chr(13)                                                                                            'IcmsDest
        SQL = SQL + " SUM(V.Valor_Icms_Origem)," + Chr(13)                                                                                             'IcmsRemet
        SQL = SQL + " SUM(V.Valor_Fcp)," + Chr(13)                                                                                                     'Fecp
        SQL = SQL + " SUM(V.FcpSt)," + Chr(13)                                                                                                         'FecpSt
        SQL = SQL + " SUM(V.ValorIcmsDifal)," + Chr(13)                                                                                                'ValorIcmsDifal
        SQL = SQL + " MAX(V.AliqSaida)," + Chr(13)                                                                                                     'AliqSaida
        SQL = SQL + " MAX(V.AliqEntrada)," + Chr(13)                                                                                                   'AliqEntrada
        'FEM
        SQL = SQL + " SUM(V.BaseIcmsSt)," + Chr(13)                                                                                                    'FemBase
        SQL = SQL + " 2," + Chr(13)                                                                                                                    'FemAliquota
        SQL = SQL + " SUM(V.ValorFem)," + Chr(13)                                                                                                      'Fem
        'DESONERAÇÃO
        SQL = SQL + " SUM(V.IcmsDeson)," + Chr(13)                                                                                                     'IcmsDeson
        SQL = SQL + " V.MotivoIcmsDeson," + Chr(13)                                                                                                    'MotivoIcmsDeson
        SQL = SQL + " V.CodBeneficio," + Chr(13)                                                                                                       'CodBeneficio
        'REGIMEARTIGO6EPTA
        SQL = SQL + " V.RegimeArtigo6Epta" + Chr(13)                                                                                                   'RegimeArtigo6Epta
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + "  V,CadProduto P," + CaminhoSistemaTerceiros + ".LOJA" + Link + "  L" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND   INSTR(P.Referencia,'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND   V.TipoNota = " + MSqlStr(TblConsViEntradas("TipoNota")) + Chr(13)
        SQL = SQL + " AND   V.TipoNotaMov = " + MSqlStr(TblConsViEntradas("TipoNotaMov")) + Chr(13)
        SQL = SQL + " AND   V.Quantidade <> 0" + Chr(13)
        SQL = SQL + " AND   V.Loja = L.Codigo" + Chr(13)
        SQL = SQL + " AND   (L.NumeroLoja = " + MSqlStr(EmpresaOrigem) + Chr(13)
        SQL = SQL + " OR   '50'||L.NumeroLoja = " + MSqlStr(EmpresaOrigem) + ")" + Chr(13)
        SQL = SQL + " AND   V.Data =  " + MSqlDat(TblConsViEntradas("Data")) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + "         P.Codigo," + Chr(13)
        SQL = SQL + "         V.Cfop," + Chr(13)
        SQL = SQL + "         V.CstIcms," + Chr(13)
        SQL = SQL + "         V.cstpis," + Chr(13)
        SQL = SQL + "         V.cstcofins," + Chr(13)
        SQL = SQL + "         V.cstipi," + Chr(13)
        SQL = SQL + "         V.AliqPis," + Chr(13)
        SQL = SQL + "         V.AliqCofins," + Chr(13)
        SQL = SQL + "         V.MotivoIcmsDeson," + Chr(13)
        SQL = SQL + "         V.CodBeneficio," + Chr(13)
        SQL = SQL + "         V.RegimeArtigo6Epta"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE EstGemsItem SET" + Chr(13)
        SQL = SQL + " CstPis = '99'," + Chr(13)
        SQL = SQL + " CstCofins = '99'" + Chr(13)
        SQL = SQL + " WHERE SUBSTR(Cfop,2) IN ('407','556','910','920')" + Chr(13)
        SQL = SQL + " AND Registro IN (SELECT Registro" + Chr(13)
        SQL = SQL + "                  FROM (" + Chr(13)
        SQL = SQL + "                         SELECT Registro,TRIM(MAX(Existe1)||MAX(Existe2)) As Ok" + Chr(13)
        SQL = SQL + "                         FROM (" + Chr(13)
        SQL = SQL + "                                 SELECT Registro," + Chr(13)
        SQL = SQL + "                                 CASE WHEN SUBSTR(Cfop,2) IN ('407','556','910','920') THEN" + Chr(13)
        SQL = SQL + "                                           'O'" + Chr(13)
        SQL = SQL + "                                     ELSE" + Chr(13)
        SQL = SQL + "                                           ' '" + Chr(13)
        SQL = SQL + "                                     END As Existe1," + Chr(13)
        SQL = SQL + "                                 CASE WHEN SUBSTR(Cfop,2) IN ('101','102','403','652','653') THEN" + Chr(13)
        SQL = SQL + "                                           'K'" + Chr(13)
        SQL = SQL + "                                     ELSE" + Chr(13)
        SQL = SQL + "                                           ' '" + Chr(13)
        SQL = SQL + "                                     END As Existe2" + Chr(13)
        SQL = SQL + "                                 FROM EstGemsItem" + Chr(13)
        SQL = SQL + "                                 WHERE Registro = " + MSqlStr(Registro) + Chr(13)
        SQL = SQL + "                               ) A" + Chr(13)
        SQL = SQL + "                           GROUP BY Registro" + Chr(13)
        SQL = SQL + "                          ) B" + Chr(13)
        SQL = SQL + "                    WHERE Ok = 'OK'" + Chr(13)
        SQL = SQL + "                   )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** SPEDOBS **********************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsSpedObs (" + Chr(13)
        SQL = SQL + "               Registro," + Chr(13)
        SQL = SQL + "               CodAjuste," + Chr(13)
        SQL = SQL + "               CodAjusteApur," + Chr(13)
        SQL = SQL + "               DescrComplementar," + Chr(13)
        SQL = SQL + "               Produto," + Chr(13)
        SQL = SQL + "               BaseCalculoIcms," + Chr(13)
        SQL = SQL + "               AliqIcms," + Chr(13)
        SQL = SQL + "               Icms," + Chr(13)
        SQL = SQL + "               Outros" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                     'REGISTRO
        SQL = SQL + " V.CodAjuste_5_3" + "," + Chr(13)                                                          'CODAJUSTE
        SQL = SQL + " V.CodAjuste_5_1" + "," + Chr(13)                                                          'CODAJUSTEAPURACAO
        SQL = SQL + " V.DescrComplementar" + "," + Chr(13)                                                      'DESCRCOMPLEMENTAR
        SQL = SQL + " NULL AS Codigo," + Chr(13)                                                                'PRODUTO
        SQL = SQL + " V.Vl_Bc_Icms" + "," + Chr(13)                                                             'BASECALCULOICMS
        SQL = SQL + " V.Aliq_Icms" + "," + Chr(13)                                                              'ALIQICMS
        SQL = SQL + " V.Vl_Icms" + "," + Chr(13)                                                                'ICMS
        SQL = SQL + " V.Vl_Outros" + Chr(13)                                                                    'OUTROS
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_OBS_C197 " + Link + " V" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** FEM **************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsSpedObs (" + Chr(13)
        SQL = SQL + "               Registro," + Chr(13)
        SQL = SQL + "               CodAjuste," + Chr(13)
        SQL = SQL + "               CodAjusteApur," + Chr(13)
        SQL = SQL + "               DescrComplementar," + Chr(13)
        SQL = SQL + "               Produto," + Chr(13)
        SQL = SQL + "               BaseCalculoIcms," + Chr(13)
        SQL = SQL + "               AliqIcms," + Chr(13)
        SQL = SQL + "               Icms," + Chr(13)
        SQL = SQL + "               Outros" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                      'REGISTRO
        SQL = SQL + " O.ObsFiscal AS CodAjuste" + "," + Chr(13)                                                  'CODAJUSTE
        SQL = SQL + " '' AS CodAjusteAPur" + "," + Chr(13)                                                       'CODAJUSTEAPURACAO
        SQL = SQL + " I.NomeOperacao" + "," + Chr(13)                                                            'DESCRCOMPLEMENTAR
        SQL = SQL + " P.Codigo" + "," + Chr(13)                                                                  'PRODUTO
        SQL = SQL + " I.BaseIcmsSt" + "," + Chr(13)                                                              'BASECALCULOICMS
        SQL = SQL + " DECODE(I.BaseIcmsSt,0,0,ROUND(I.ValorFem/I.BaseIcmsSt*100,2)) AS AliqIcms" + "," + Chr(13) 'ALIQICMS
        SQL = SQL + " I.ValorFem  AS Icms" + "," + Chr(13)                                                       'ICMS
        SQL = SQL + " 0 AS Outros" + Chr(13)                                                                     'OUTROS
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_OBS_FISCAL" + Link + " O," + Chr(13)
        SQL = SQL + "       " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " I," + Chr(13)
        SQL = SQL + "       CadProduto P" + Chr(13)
        SQL = SQL + " WHERE O.ChaveRegistro = I.ChaveRegistro" + Chr(13)
        SQL = SQL + " AND   I.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND   INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND   O.Data = I.Data" + Chr(13)
        SQL = SQL + " AND   I.Data =  " + MSqlDat(TblConsViEntradas("Data")) + Chr(13)
        SQL = SQL + " AND   O.ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** SERV *************************************************************************
        '************************************************************************************************************************
        On Error Resume Next
        SQL = " INSERT INTO EstGemsServ (" + Chr(13)
        SQL = SQL + "                             Registro," + Chr(13)
        SQL = SQL + "                             Produto," + Chr(13)
        SQL = SQL + "                             Horas," + Chr(13)
        SQL = SQL + "                             Quantidade," + Chr(13)
        SQL = SQL + "                             Unitario," + Chr(13)
        SQL = SQL + "                             Total," + Chr(13)
        SQL = SQL + "                             Iss," + Chr(13)
        SQL = SQL + "                             Desconto," + Chr(13)
        SQL = SQL + "                             Custo," + Chr(13)
        SQL = SQL + "                             PisBase," + Chr(13)
        SQL = SQL + "                             Pis," + Chr(13)
        SQL = SQL + "                             CofinsBase," + Chr(13)
        SQL = SQL + "                             Cofins," + Chr(13)
        SQL = SQL + "                             Decreto," + Chr(13)
        SQL = SQL + "                             Descricao1," + Chr(13)
        SQL = SQL + "                             Descricao2," + Chr(13)
        SQL = SQL + "                             Descricao3," + Chr(13)
        SQL = SQL + "                             Descricao4" + Chr(13)
        SQL = SQL + "                       )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                            'Produto
        SQL = SQL + " NULL AS Horas," + Chr(13)                                                 'Horas
        SQL = SQL + " SUM(Nvl(V.Quantidade,0))  AS Quantidade," + Chr(13)                       'Quantidade
        SQL = SQL + " TRUNC(SUM(Nvl(V.Total,0)),4) / SUM(Nvl(V.Quantidade,0)) AS Unitario," + Chr(13)    'Unitario
        SQL = SQL + " TRUNC(SUM(Nvl(V.Total,0)),4) AS Total," + Chr(13)                         'Total
        SQL = SQL + " SUM(Nvl(V.Iss,0))  AS Iss," + Chr(13)                                     'Iss
        SQL = SQL + " SUM(Nvl(V.Desconto,0))  AS Desconto," + Chr(13)                           'Desconto
        SQL = SQL + "  0," + Chr(13)                                                            'Custo
        SQL = SQL + " SUM(Nvl(V.PisBase,0))  AS PisBase," + Chr(13)                             'PisBase
        SQL = SQL + " SUM(Nvl(V.Pis,0))  AS Pis," + Chr(13)                                     'Pis
        SQL = SQL + " SUM(Nvl(V.CofinsBase,0))  AS CofinsBase," + Chr(13)                       'CofinsBase
        SQL = SQL + " SUM(Nvl(V.Cofins,0))  AS Cofins," + Chr(13)                               'Cofins
        SQL = SQL + " '0000'," + Chr(13)                                                        'Decreto
        SQL = SQL + " V.Descricao1 AS Descricao1," + Chr(13)                                    'Descricao1
        SQL = SQL + " NULL AS Descricao2," + Chr(13)                                            'Descricao2
        SQL = SQL + " NULL AS Descricao3," + Chr(13)                                            'Descricao3
        SQL = SQL + " NULL AS Descricao4 " + Chr(13)                                            'Descricao4
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ". VI_SL_ENTRADAS_SERVICO" + Link + "  V, CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND   V.Data =  " + MSqlDat(TblConsViEntradas("Data")) + Chr(13)
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND    INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
        SQL = SQL + " GROUP BY P.Codigo, V.Descricao1" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        On Error GoTo 0
        '************************************************************************************************************************
        '***************************************** CIAP *************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsCaf (" + Chr(13)
        SQL = SQL + "             Registro," + Chr(13)
        SQL = SQL + "             Produto," + Chr(13)
        SQL = SQL + "             Ciap," + Chr(13)
        SQL = SQL + "             DescricaoCaf, " + Chr(13)
        SQL = SQL + "             ClasseContabil," + Chr(13)
        SQL = SQL + "             CCusto," + Chr(13)
        SQL = SQL + "             CreditoIcms," + Chr(13)
        SQL = SQL + "             CreditoIcmsSt, " + Chr(13)
        SQL = SQL + "             CreditoIcmsCt," + Chr(13)
        SQL = SQL + "             CreditoIcmsDa," + Chr(13)
        SQL = SQL + "             IcmsDifal " + Chr(13)
        SQL = SQL + "             )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)                                                                      'Produto
        SQL = SQL + " DECODE(V.Ciap,'S','X',NULL) AS Ciap," + Chr(13)                                           'Ciap
        SQL = SQL + " V.DescricaoCaf, " + Chr(13)                                                               'Descricao
        SQL = SQL + " TRIM(TO_CHAR(V.ClasseContabil,'00')) AS Classe," + Chr(13)                                'Classe
        SQL = SQL + " '00000' AS CCusto," + Chr(13)                                                             'CCusto
        SQL = SQL + " I.CreditoIcms," + Chr(13)                                                                 'CreditoIcms
        SQL = SQL + " I.CreditoIcmsSt, " + Chr(13)                                                              'CreditoIcmsSt
        SQL = SQL + " I.CreditoIcmsCt," + Chr(13)                                                               'CreditoIcmsCt
        SQL = SQL + " I.CreditoIcmsDa, " + Chr(13)                                                              'CreditoIcmsDa
        SQL = SQL + " I.IcmsDifal " + Chr(13)                                                                   'IcmsDifal
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_CAF" + Link + " V," + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_CAF_FISCAIS" + Link + " I,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = I.ChaveRegistro " + Chr(13)
        SQL = SQL + " AND   V.Codigo = I.Codigo" + Chr(13)
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND    INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND   NVL(V.ClasseContabil,0) <> 0" + Chr(13)
        SQL = SQL + " AND   V.Data =  " + MSqlDat(TblConsViEntradas("Data")) + Chr(13)
        SQL = SQL + " AND   V.ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsPagar (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Ordem," + Chr(13)
        SQL = SQL + " Vencimento," + Chr(13)
        SQL = SQL + " Programacao," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " DescontoData," + Chr(13)
        SQL = SQL + " DescontoValor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " PagarOk," + Chr(13)
        SQL = SQL + " Duplicata)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        If UsuarioBanco = "ORACLE" Then
            SQL = SQL + " LPad(SUBSTR(I.NUM_PARC,1,Decode(InStr(I.NUM_PARC,'/'),0,Length(I.NUM_PARC),InStr(I.NUM_PARC,'/')-1)),2,'0')," + Chr(13)  'ORDEM
        End If
        If UsuarioBanco = "PG" Then
            SQL = SQL + " LPAD(I.NUM_PARC,2,'0')," + Chr(13)                                                    'ORDEM
        End If
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'VENCIMENTO
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'PROGRAMACAO
        SQL = SQL + " I.VL_PARC," + Chr(13)                                                                     'VALOR
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'DESCONTODATA
        SQL = SQL + " 0," + Chr(13)                                                                             'DESCONTOVALOR
        SQL = SQL + " " + MSqlStr(Empresa) + "," + Chr(13)                                                      'EMPRESA
        SQL = SQL + " NULL," + Chr(13)                                                                          'PAGAROK
        SQL = SQL + " I.NUM_TIT" + Chr(13)                                                                      'DUPLICATA
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_C141" + Link + " I" + Chr(13)
        SQL = SQL + " WHERE I.ChaveRegistro =  " + MSqlNum(TblConsViEntradas("ChaveRegistro"))
        SQL = SQL + " AND   I.Num_Tit =  " + MSqlStr(TblConsViEntradas("NumDoc"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** CST DE ICMS 500NACIONAL ******************************************************
        '************************************************************************************************************************
        If RegimeApuracao = 0 Then
            SQL = " UPDATE EstGemsItem SET" + Chr(13)
            SQL = SQL + " Cst = '060'" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Cst = '500'"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        '***************************************** EMPRESA SIMPLES NACIONAL *****************************************************
        '************************************************************************************************************************
        If RegimeApuracao = 0 Then
            '********************************************************************************************************************
            '**************  RETIRADO  - DARLAN 07/03/2018 - PROC 224266 ****** SOMENTE CST 300 E 900 ***************************
            '********************************************************************************************************************
            SQL = " UPDATE EstGemsItem SET" + Chr(13)
            SQL = SQL + " CstPis = '99'," + Chr(13)
            SQL = SQL + " CstCofins = '99'," + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " BaseIcmsSt = 0," + Chr(13)
            SQL = SQL + " BaseIcmsStRec = 0," + Chr(13)
            SQL = SQL + " Basest = 0," + Chr(13)
            SQL = SQL + " Icms = 0," + Chr(13)
            SQL = SQL + " IcmsSt = 0," + Chr(13)
            SQL = SQL + " ValorIcms = 0," + Chr(13)
            SQL = SQL + " ValorSt = 0," + Chr(13)
            SQL = SQL + " ValorStNaoDestacado = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Cst IN ('000','020','101','102','103','201','202','203')"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " UPDATE EstGems SET" + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " Icms = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        '***************************************** CODBENEFICIO *****************************************************************
        '************************************************************************************************************************
        SQL = " UPDATE EstGemsItem SET" + Chr(13)
        SQL = SQL + "CodBeneficio = NULL" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
        SQL = SQL + " AND    CodBeneficio IS NOT NULL"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ELIMINANDO VIEW FISCAIS ******************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGemsFiscais (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Aliquota," + Chr(13)
        SQL = SQL + " AliquotaSimples," + Chr(13)
        SQL = SQL + " IcmsBase," + Chr(13)
        SQL = SQL + " IcmsBaseSimples," + Chr(13)
        SQL = SQL + " IcmsSt," + Chr(13)
        SQL = SQL + " IcmsIsento," + Chr(13)
        SQL = SQL + " IcmsOutras," + Chr(13)
        SQL = SQL + " Cst," + Chr(13)
        SQL = SQL + " ReducaoIcms," + Chr(13)
        SQL = SQL + " IpiBase," + Chr(13)
        SQL = SQL + " IpiIsento," + Chr(13)
        SQL = SQL + " IpiOutras," + Chr(13)
        SQL = SQL + " IpiCredito," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Cfop," + Chr(13)
        SQL = SQL + " Decreto," + Chr(13)
        SQL = SQL + " IpiImposto," + Chr(13)
        SQL = SQL + " IcmsImposto," + Chr(13)
        SQL = SQL + " IcmsImpostoSimples," + Chr(13)
        SQL = SQL + " PisBase," + Chr(13)
        SQL = SQL + " Pis," + Chr(13)
        SQL = SQL + " CofinsBase," + Chr(13)
        SQL = SQL + " Cofins," + Chr(13)
        SQL = SQL + " ValorIcmsDifal," + Chr(13)
        SQL = SQL + " AliqSaida," + Chr(13)
        SQL = SQL + " AliqEntrada," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " Fecp," + Chr(13)
        SQL = SQL + " FecpSt)" + Chr(13)
        SQL = SQL + " SELECT I.Registro                                                      AS Registro," + Chr(13)
        If RegimeApuracao <> "0" Then
            SQL = SQL + "         I.Icms                                                     AS Aliquota," + Chr(13)
            SQL = SQL + "         0                                                          AS AliquotaSimples," + Chr(13)
            SQL = SQL + "         SUM(I.BaseIcms)                                            AS IcmsBase," + Chr(13)
            SQL = SQL + "         SUM(I.BaseIcms_Simples)                                    AS IcmsBaseSimples," + Chr(13)
            SQL = SQL + "         SUM(NVL(I.ValorIcmsSt,0) +  NVL(I.FecpSt,0))               AS IcmsSt," + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                   FROM LivSTributaria" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                              WHERE Tipo = 'IS'" + Chr(13)
            Else
                SQL = SQL + "                              WHERE TipoSimples = 'IS'" + Chr(13)
            End If
            SQL = SQL + "                                )" + Chr(13)
            SQL = SQL + "                     )" + Chr(13)
            SQL = SQL + "              ), 0)" + Chr(13)
            SQL = SQL + "         +" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi-Vi.BaseIcms - NVL(Vi.DespAcesNT,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND NVL(Vi.Reducao, 0)<>0" + Chr(13)
            SQL = SQL + "                 AND Vi.BaseIcms > 0" + Chr(13)
            SQL = SQL + "            ), 0)" + Chr(13)
            SQL = SQL + "         -" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "                 AND Substr(Vi.Cst,2) in ('20', '70')" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "            ), 0)" + Chr(13)
            SQL = SQL + "         -" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = VI.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20', '70')" + Chr(13)
            SQL = SQL + "            ), 0)                                                                     AS IcmsIsento," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) + NVL(Vi.DespAcesNT,0) + NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGems Vg," + Chr(13)
            SQL = SQL + "                     EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND  Vg.Registro = Vi.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND (Vi.BaseIcms = 0 AND Vi.Baseicms_Simples = 0)" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                  FROM LivSTributaria" + Chr(13)
            SQL = SQL + "                                 WHERE Codigo <> '500'" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                               AND Tipo IN ('OU','ST')" + Chr(13)
            Else
                SQL = SQL + "                               AND TipoSimples IN ('OU','ST')" + Chr(13)
            End If
            SQL = SQL + "                               )" + Chr(13)
            SQL = SQL + "                     OR   Vi.Reducao = 0 And Vi.Cst = '051' And Vi.BaseIcms = 0" + Chr(13)
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + "              AND    SUBSTR(VI.Cst,2,2) NOT IN ('10','70')" + Chr(13)
            SQL = SQL + "            ),0)       " + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(NVL(Vi.RegimeArtigo6Epta,0))" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "            ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.DespAcesNT)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND (NVL(Vi.Reducao, 0) <> 0 AND Vi.BaseIcms > 0 OR SUBSTR(VI.Cst,2) NOT IN ('10','70'))" + Chr(13)
            SQL = SQL + "            ),0)" + Chr(13)
            SQL = SQL + "         +" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total - Vi.BaseIcms - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND Substr(Vi.Cst,2) IN ('10','70')" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = 0" + Chr(13)
            SQL = SQL + "                 AND ((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) > 0 OR NVL(Vi.ValorStNaoDestacado,0) > 0)" + Chr(13)
            SQL = SQL + "             ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.Total,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst,2) = '60'" + Chr(13)
            SQL = SQL + "                 AND (Vi.ValorIcmsSt + Vi.ValorStNaoDestacado) = 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.Segfrete,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop,2) IN ('202','411')" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Nvl(VI.Total, 0) - (Nvl(VI.BaseIcms,0)))" + Chr(13)
            SQL = SQL + "               FROM EstgemsItem VI" + Chr(13)
            SQL = SQL + "              WHERE VI.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND VI.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND VI.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND VI.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                AND VI.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND SUBSTR(VI.Cst, 2) = '00'" + Chr(13)
            SQL = SQL + "                AND VI.Desconto = 0" + Chr(13)
            SQL = SQL + "                AND VI.DespAcesNt = 0" + Chr(13)
            SQL = SQL + "                AND VI.ValorIcmsDiferido = 0" + Chr(13)
            SQL = SQL + "                AND SUBSTR(VI.Cfop, 2) = '202'" + Chr(13)
            SQL = SQL + "             ),0)" + Chr(13)
            SQL = SQL + "                                                                    AS IcmsOutras," + Chr(13)
            SQL = SQL + "        I.Cst                                                       AS Cst," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - Vi.Ipi - Vi.BaseIcms)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND NVL(Vi.Reducao, 0) <> 0" + Chr(13)
            SQL = SQL + "                AND Vi.BaseIcms > 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        -" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "              FROM  EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst IN ('020','051')" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "              AND   Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "              AND   (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        -" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = Vi.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20','51', '70')" + Chr(13)
            SQL = SQL + "              ), 0)                                                 AS ReducaoIcms," + Chr(13)
        Else
            SQL = SQL + "       0 AS Aliquota," + Chr(13)
            SQL = SQL + "       0 AS AliquotaSimples," + Chr(13)
            SQL = SQL + "       0 AS IcmsBase," + Chr(13)
            SQL = SQL + "       0 AS IcmsBaseSimples," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0))) FROM EstGemsItem Vi WHERE Vi.Registro = I.Registro),0) AS IcmsSt," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT) FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples = 'IS'),0) AS IcmsIsento," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT +  NVL(Vi.RegimeArtigo6Epta,0))  FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples IN('OU','ST')),0) AS IcmsOutras," + Chr(13)
            SQL = SQL + "       I.Cst," + Chr(13)
            SQL = SQL + "       0                                                        AS ReducaoIcms," + Chr(13)
        End If
        SQL = SQL + "        0                                                           AS IpiBase," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiIsento," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiOutras," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Ipi)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ),0)                                                    AS IpiCredito," + Chr(13)
        SQL = SQL + "        G.TipoMovimento                                             AS TipoMovimento," + Chr(13)
        SQL = SQL + "        I.Cfop                                                      AS Cfop," + Chr(13)
        SQL = SQL + "        '0000'                                                      AS Decreto," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Ipi)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS IpiImposto," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.ValorIcms)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS IcmsImposto," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.ValorIcms_Simples)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS IcmsImpostoSimples," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.PisBase)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "             ), 0)                                                  AS PisBase," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Pis)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS Pis," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.CofinsBase)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS CofinsBase," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Cofins)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                  AS Cofins," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.ValorIcmsDifal)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                  AS ValorIcmsDifal," + Chr(13)
        SQL = SQL + "        MAX(NVL(I.AliqSaida,0))                                    AS AliqSaida," + Chr(13)
        SQL = SQL + "        MAX(NVL(I.AliqEntrada,0))                                  AS AliqEntrada," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(DECODE(NVL(Vi.Icms_Simples,0),0,0,NVL(Vi.SegFrete,0)))" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS SegFrete," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Fecp)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                  AS Fecp," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.FecpSt)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                  AS FecpSt" + Chr(13)
        SQL = SQL + " FROM   EstGems G," + Chr(13)
        SQL = SQL + "        EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
        '************************************************************************************************************************
        '************************************************ SOMENTE ESTA PARTE SERÁ DIFERENTE *************************************
        '************************************************************************************************************************
        SQL = SQL + " AND    G.Registro = " + MSqlStr(Registro) + Chr(13)
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + "          I.Registro," + Chr(13)
        SQL = SQL + "          I.Icms," + Chr(13)
        SQL = SQL + "          G.TipoMovimento," + Chr(13)
        SQL = SQL + "          I.Cfop," + Chr(13)
        SQL = SQL + "          I.Cst," + Chr(13)
        SQL = SQL + "          I.Reducao," + Chr(13)
        SQL = SQL + "          G.ValorContabil," + Chr(13)
        SQL = SQL + "          G.SituacaoDocFiscal" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE EstGemsFiscais SET" + Chr(13)
        SQL = SQL + " AliquotaSimples = 0," + Chr(13)
        SQL = SQL + " IcmsBaseSimples = NVL(IcmsBaseSimples,0)," + Chr(13)
        SQL = SQL + " IcmsImpostoSimples = NVL(IcmsImpostoSimples,0)" + Chr(13)
        '************************************************************************************************************************
        '************************************************ SOMENTE ESTA PARTE SERÁ DIFERENTE *************************************
        '************************************************************************************************************************
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE EstGemsFiscais SET" + Chr(13)
        SQL = SQL + " AliquotaSimples = ROUND(IcmsImpostoSimples / IcmsBaseSimples * 100,2)" + Chr(13)
        '************************************************************************************************************************
        '************************************************ SOMENTE ESTA PARTE SERÁ DIFERENTE *************************************
        '************************************************************************************************************************
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + " AND   IcmsBaseSimples <> 0" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE EstGemsFiscais SET" + Chr(13)
        SQL = SQL + " AliquotaSimples = 0," + Chr(13)
        SQL = SQL + " IcmsBaseSimples = NVL(IcmsBaseSimples,0)," + Chr(13)
        SQL = SQL + " IcmsImpostoSimples = NVL(IcmsImpostoSimples,0)" + Chr(13)
        '************************************************************************************************************************
        '************************************************ SOMENTE ESTA PARTE SERÁ DIFERENTE *************************************
        '************************************************************************************************************************
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE EstGemsFiscais @@F@@ SET" + Chr(13)
        SQL = SQL + " @@F.@@AliquotasImples = (SELECT Max (NVL (I.Icms_Simples,0))" + Chr(13)
        SQL = SQL + "                          FROM   EstGemsItem I" + Chr(13)
        SQL = SQL + "                          WHERE @@F.@@Registro = I.Registro" + Chr(13)
        '************************************************************************************************************************
        '************************************************ SOMENTE ESTA PARTE SERÁ DIFERENTE *************************************
        '************************************************************************************************************************
        SQL = SQL + "                          AND   I.Registro = " + MSqlStr(Registro) + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + "                          AND   NVL (I.BaseIcms_Simples,0) <>0" + Chr(13)
        SQL = SQL + "                     )" + Chr(13)
        SQL = SQL + " WHERE NVL (@@F.@@IcmsBaseSimples,0) <>0" + Chr(13)
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '************************************************************************************************************************
        '***************************************** FIM DO ELIMINANDO VIEW FISCAIS ***********************************************
        '************************************************************************************************************************
1000
        TblConsViEntradas.MoveNext
    Wend
    Set TblConsViEntradas = Nothing
    '****************************************************************************************************************************
    If VerEstProc > 0 Then
        MsgBox "Existem notas que já foram processadas no estoque fiscal." + Chr(13) + "Ao importar o Movimento, AS notas serão excluidas do Estoque Fiscal," + Chr(13) + "sendo necessário o reprocesso após a importação que pode ser feita no caminho:" + Chr(13) + "Estoque Fiscal -> Movimentações", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    GemsAnalise
End Sub
Private Sub ExcluirGems()
        SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsPagar " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsAplicacao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsServ " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsCaf " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstgemsSpedObs" + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE LivPisCofinsGems" + Chr(13)
        SQL = SQL + " WHERE Gems     IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE LivPisCofinsPedidoDvCli" + Chr(13)
        SQL = SQL + " WHERE Pedido   IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        SQL = SQL + " AND   TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + " AND   BloqueioFinal IS NULL" + Chr(13)
        '************************************************************************************************************************
        If ListaChave.ListCount <> 0 Then
            SQL = SQL + " AND (" + Chr(13)
            For A = 0 To ListaChave.ListCount - 1
                If A = 0 Then
                    SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                Else
                    SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
                End If
            Next A
            SQL = SQL + "     )" + Chr(13)
        End If
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub GeraGuias()
    '*****************************************************************************************************************************
    Gare = ""
    GareAutenticacao = ""
    GareCodReceita = ""
    GareData = "01/01/2000"
    GareNaoCalc = ""
    GareObservacao = ""
    GarePagamento = "01/01/2000"
    GareReferencia = ""
    GareValor = 0
    '*****************************************************************************************************************************
    Gnre = ""
    GnreAutenticacao = ""
    GnreCodReceita = ""
    GnreData = "01/01/2000"
    GnreNaoCalc = ""
    GnreObservacao = ""
    GnrePagamento = "01/01/2000"
    GnreReferencia = ""
    GnreValor = 0
    '*****************************************************************************************************************************
    GuiaFcp = ""
    GuiaFcpAutenticacao = ""
    GuiaFcpCodReceita = ""
    GuiaFcpData = "01/01/2000"
    GuiaFcpNaoCalc = ""
    GuiaFcpObservacao = ""
    GuiaFcpPagamento = "01/01/2000"
    GuiaFcpReferencia = ""
    GuiaFcpSt = ""
    GuiaFcpStData = "01/01/2000"
    GuiaFcpValor = 0
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_GUIAS" + Link + Chr(13)
    SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(TblConsViEntradas("ChaveRegistro"))
    '*****************************************************************************************************************************
    Set TblConsGuia = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsGuia.EOF) Then
        TblConsGuia.MoveFirst
        While Not (TblConsGuia.EOF)
            If MNull(TblConsGuia("IndicadorGuia")) = "0" Then
                If MVal(TblConsGuia("GareValor")) <> 0 Then
                    Gare = MNull(TblConsGuia("Gare"))
                    GareAutenticacao = MNull(TblConsGuia("GareAutent"))
                    GareCodReceita = MNull(TblConsGuia("GareCodReceita"))
                    GareData = Format(TblConsGuia("GareData"), "DD/MM/YYYY")
                    GareNaoCalc = ""
                    GareObservacao = MNull(TblConsGuia("GareObservacao"))
                    GarePagamento = Format(TblConsGuia("GarePagto"), "DD/MM/YYYY")
                    GareReferencia = MNull(TblConsGuia("GareReferencia"))
                    GareValor = MVal(TblConsGuia("GareValor"))
                End If
            End If
            If MNull(TblConsGuia("IndicadorGuia")) = "1" Then
                If MVal(TblConsGuia("GnreValor")) <> 0 Then
                    Gnre = MNull(TblConsGuia("Gnre"))
                    GnreAutenticacao = MNull(TblConsGuia("GnreAutent"))
                    GnreCodReceita = MNull(TblConsGuia("GnreCodReceita"))
                    GnreData = Format(TblConsGuia("GnreData"), "DD/MM/YYYY")
                    GnreNaoCalc = ""
                    GnreObservacao = MNull(TblConsGuia("GnreObservacao"))
                    GnrePagamento = Format(TblConsGuia("GnrePagto"), "DD/MM/YYYY")
                    GnreReferencia = MNull(TblConsGuia("GnreReferencia"))
                    GnreValor = MVal(TblConsGuia("GnreValor"))
                End If
            End If
            If MNull(TblConsGuia("IndicadorGuia")) = "2" Then
                If MVal(TblConsGuia("GnreValor")) <> 0 Then
                    GuiaFcp = MNull(TblConsGuia("Gnre"))
                    GuiaFcpAutenticacao = MNull(TblConsGuia("GnreAutent"))
                    GuiaFcpCodReceita = MNull(TblConsGuia("GnreCodReceita"))
                    GuiaFcpData = Format(TblConsGuia("GnreData"), "DD/MM/YYYY")
                    GuiaFcpNaoCalc = ""
                    GuiaFcpObservacao = MNull(TblConsGuia("GnreObservacao"))
                    GuiaFcpPagamento = Format(TblConsGuia("GnrePagto"), "DD/MM/YYYY")
                    GuiaFcpReferencia = MNull(TblConsGuia("GnreReferencia"))
                    GuiaFcpSt = MNull(TblConsGuia("Gnre"))
                    GuiaFcpStData = Format(TblConsGuia("GnreData"), "DD/MM/YYYY")
                    GuiaFcpValor = MVal(TblConsGuia("GnreValor"))
                End If
            End If
            TblConsGuia.MoveNext
        Wend
    End If
    Set TblConsGuia = Nothing
End Sub
Private Sub EstGemsSequence(ByVal Sequence As String)
    '****************************************************************************************************************************
    If SequenceExiste(Sequence) = False Then
        '************************************************************************************************************************
        SQL = "SELECT MAX(Registro) FROM EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Inicio = MVal(Mid(TblCons(0), 3)) + 1
        Fim = 999999
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT BY 1 START WITH " + CStr(Val(Inicio)) + " CACHE 1000 MAXVALUE " + CStr(Val(Fim)) + " MINVALUE " + CStr(Inicio) + " CYCLE ORDER"
            CriaObjeto (SQL)
        End If
        '************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT 1 MINVALUE " + CStr(Inicio) + " MAXVALUE " + CStr(Val(Fim)) + " START " + CStr(Val(Inicio)) + " CYCLE"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Public Function PedidoAnaliseFk() As Boolean
'********************************************************************************************************************************
    If ChkFk.Value = False Then Exit Function
    '****************************************************************************************************************************
    ErroOk = False
    PedidoAnaliseFk = False
    Open PastaLinner + "ANALISE.TXT" For Output As #1
    Close #1
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CFOP PEDIDOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Emissao AS Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.Cfop,'NULO') As Cfop" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.Cfop,'X') NOT IN (SELECT Codigo FROM LivCfop)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "PEDIDOS COM CFOP INVALIDO"
        Print #1, "-------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CFOP", 10)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumeroNota AS NumDoc," + Chr(13)
            SQL = SQL + "        E.Serie AS SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("Cfop"), 10)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        PedidoAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST ICMS PEDIDOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Emissao AS Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstIcms,'NULO') As CstIcms" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstIcms,'X') NOT IN (SELECT Codigo FROM LivSTributaria)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "PEDIDOS COM CST ICMS INVALIDO"
        Print #1, "------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CSTICMS", 10)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumeroNota AS NumDoc," + Chr(13)
            SQL = SQL + "        E.Serie AS SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstIcms"), 10)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        PedidoAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST PIS/COFINS PEDIDOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Emissao AS Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstPis,'NULO') As CstPis" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstPis,'X') NOT IN (SELECT Codigo FROM LivSTributariaPisCofins)" + Chr(13)
    If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "PEDIDOS COM CST PIS/COFINS INVALIDO"
        Print #1, "------------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CST PIS/COFINS", 12)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumeroNota AS NumDoc," + Chr(13)
            SQL = SQL + "        E.Serie AS SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstPis"), 12)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        PedidoAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblMsnEmp = "ANALISANDO CST IPI PEDIDOS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       I.ChaveRegistro," + Chr(13)
    SQL = SQL + "       L.NumeroLoja," + Chr(13)
    SQL = SQL + "       I.Emissao AS Data," + Chr(13)
    SQL = SQL + "       I.Codigo As Produto," + Chr(13)
    SQL = SQL + "       NVL(I.CstIpi,'NULO') As CstIpi" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_PRODUTOS" + Link + " I," + Chr(13)
    SQL = SQL + "       " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + "       VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE I.Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "  AND   I.Loja = L.Codigo" + Chr(13)
    SQL = SQL + "  AND   V.Empresa = LPAD(L.NumeroLoja,4,'0')" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "  AND   NVL(I.CstIpi,'X') NOT IN (SELECT Codigo FROM LivSTributariaIpi)" + Chr(13)
     If ListaChave.ListCount <> 0 Then
         SQL = SQL + PLstSel("A", ListaChave, 12, "L", False, "I.ChaveRegistro") + Chr(13)
    End If
   Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Open PastaLinner + "ANALISE.TXT" For Append As #1
        Print #1, "PEDIDOS COM CST IPI INVALIDO"
        Print #1, "------------------------------------"
        Print #1, MCenterSt("CHAVEREGISTRO", 15);
        Print #1, MCenterSt("EE", 5);
        Print #1, MCenterSt("LJ", 5);
        Print #1, MCenterSt("DATA", 12);
        Print #1, MCenterSt("DOCUMENTO", 15);
        Print #1, MRightSt("VALOR", 12);
        Print #1, MCenterSt("PRODUTO", 10);
        Print #1, MCenterSt("CST IPI", 12)
        Print #1,
        While Not (TblCons.EOF)
            SQL = " SELECT " + Chr(13)
            SQL = SQL + "        E.Empresa," + Chr(13)
            SQL = SQL + "        E.NumeroNota AS NumDoc," + Chr(13)
            SQL = SQL + "        E.Serie AS SerieDoc," + Chr(13)
            SQL = SQL + "        E.ValorTotal" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + " E" + Chr(13)
            SQL = SQL + " WHERE E.ChaveRegistro = " + MSqlNum(TblCons("ChaveRegistro"))
            Set TblConsCab = AbreTabela.SqlSELECT(SQL)
            Print #1, MCenterSt(TblCons("ChaveRegistro"), 15);
            Print #1, MCenterSt(EmpresaBase, 5);
            Print #1, MCenterSt(TblCons("NumeroLoja"), 5);
            Print #1, MCenterSt(Format(TblCons("Data"), "DD/MM/YYYY"), 12);
            Print #1, MCenterSt(TblConsCab("NumDoc") + "-" + TblConsCab("SerieDoc"), 15);
            Print #1, PFormat(TblConsCab("ValorTotal"), "9999.999#,##");
            Print #1, MCenterSt(TblCons("Produto"), 10);
            Print #1, MCenterSt(TblCons("CstIpi"), 12)
            Set TblConsCab = Nothing
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Print #1,
        Close #1
        ErroOk = True
        PedidoAnaliseFk = True
        ImportacaoOk = False
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If ErroOk = True Then
        Arq = PastaLinner + "ANALISE.TXT"
        Set Chamada = CreateObject("Wscript.Shell")
        Chamada.Run "Notepad.Exe " + Arq, 1, 1
        Set Chamada = Nothing
    End If
    '****************************************************************************************************************************
End Function
'********************************************************************************************************************************
Private Sub Pedidos()
    '****************************************************************************************************************************
    Dim RegApur As String
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    Dim VerEstProc As Integer
    '****************************************************************************************************************************
    Sistema = "Pedidos"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    If PedidoAnaliseFk = True Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT RegApur FROM LivCadEmpresa " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(EmpresaBase) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    RegApur = MNull(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND EstoqueFiscalOK = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND TipoGems IN ('7') " + Chr(13)
    SQL = SQL + " AND DocumentoEspecie = 'NF' " + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerEstProc = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM ContLancamento " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Origem = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND SUBSTR(Historico,1,5) = '(CMV)'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerCmv = TblCons(0)
    Set TblCons = Nothing
    If VerCmv <> 0 Then
        MsgBox "Existem Lançamentos de CMV na Contabilidade para esta Seleção." + Chr(13) + "Terá que ser Excluido para uma nova importação...", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or ListaChave.ListCount <> 0 Then
            SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsPagar " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsAplicacao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsServ " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsCaf " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstgemsSpedObs" + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'NF'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT DataPedido FROM VendaPedido " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoComissao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoParcela " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoServ " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
    '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoSpedObs " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedido " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        SQL = SQL + " AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE NotaInutilizada " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    'SEQUENCE - VENDAPEDIDO
    '****************************************************************************************************************************
    Sequence = UCase("" + UsuarioOracle + ".Seq_VendaPedido" + EmpresaBase)
    '****************************************************************************************************************************
    If SequenceExiste(Sequence) = False Then
        '************************************************************************************************************************
        SQL = "SELECT MAX(Registro) FROM VendaPedido " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Inicio = MVal(Mid(TblCons(0), 3)) + 1
        Fim = 999999
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT BY 1 START WITH " + CStr(Val(Inicio)) + " CACHE 1000 MAXVALUE " + CStr(Val(Fim)) + " MINVALUE " + CStr(Inicio) + " CYCLE ORDER"
            CriaObjeto (SQL)
        End If
        '************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT 1 MINVALUE " + CStr(Inicio) + " MAXVALUE " + CStr(Val(Fim)) + " START " + CStr(Val(Inicio)) + " CYCLE"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + "  VI" + Chr(13)
    SQL = SQL + " WHERE VI.Empresa = " + CStr(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   VI.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " NOT EXISTS (" + Chr(13)
    SQL = SQL + "             SELECT 1 FROM VendaPedido VP" + Chr(13)
    SQL = SQL + "             WHERE VP.Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "             AND   VP.DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "             AND   VP.RegFiscal = TRIM(TO_CHAR(NVL(Vi.ChaveRegistro,0),'0000000000'))" + Chr(13)
    SQL = SQL + "             )" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
           Else
              SQL = SQL + "      OR ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    SQL = SQL + "  ORDER BY VI.Data,VI.ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
        Termometro.Visible = True
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsVendaPedido.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
100
        '************************************************************************************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
        End If
        If UsuarioBanco = "PG" Then
            SQL = " SELECT NEXTVAL(" + MSqlStr(Sequence) + ") AS Reg"
        End If
        Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
        Registro = EmpresaBase + PFormat(TblVendaPedido("Reg"), "##############") ' PEDIDOSREGISTRO
        Set TblVendaPedido = Nothing
        '************************************************************************************************************************
        SQL = " SELECT Registro FROM VendaPedido" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           Set TblCons = Nothing
           GoTo 100
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        DataPedido = Format(TblConsVendaPedido("Data"), "DD/MM/YYYY")
        DataMovimento = Format(TblConsVendaPedido("Data"), "DD/MM/YYYY")
        If Left(TblConsVendaPedido("Cfop"), 1) < "5" Then
           EntSai = "E"
        Else
           EntSai = "S"
        End If
        Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblConsVendaPedido("Empresa")), "####"), "Emp"), "##")
        Condicao = "00"
        Comissao = 0
        EmitidoOk = ""
        BoletoOk = ""
        ChaveNfe = MNull(TblConsVendaPedido("NotaE"))
        Serie = MNull(TblConsVendaPedido("Serie"))
        Nota = TblConsVendaPedido("NumeroNota")
        ContabilCalcular = ""
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CodPessoas" + Chr(13)
        SQL = SQL + " WHERE Tipo = " + MSqlStr("DES") + Chr(13)
        SQL = SQL + " AND   Pessoas = " + MSqlNum(TblConsVendaPedido("Destino")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox " Cliente não importado: " + MSqlNum(TblConsVendaPedido("Destino")) + "! Importe Dados Cadastrais!", vbExclamation, "Atenção ..."
            ImportacaoCancelada = True: Exit Sub
        Else
            Destinatario = TblCons("Codigo")
        End If
        '************************************************************************************************************************
        Transportador = "00000-0/000"
        Placa = ""
        Frete = "1"
        Associado = "0000"
        DocVinculo = ""
        Prazo = "0"
        Cupom = TblConsVendaPedido("Cupom")
        ChvRegistro = TblConsVendaPedido("ChaveRegistro")
        OutrosDescontos = TblConsVendaPedido("OutrosDescontos")
        SegFrete = TblConsVendaPedido("ValorSeguro") + TblConsVendaPedido("ValorFrete")
        Desconto = TblConsVendaPedido("Desconto")
        DespAces = MVal(TblConsVendaPedido("Despesas")) + MVal(TblConsVendaPedido("AcrescimoValor"))
        Icms = Round(TblConsVendaPedido("ValorIcms"), 2)
        Ipi = TblConsVendaPedido("ValorIpi")
        BaseIpi = TblConsVendaPedido("BaseIpi")
        BaseIcms = TblConsVendaPedido("BaseIcms")
        BaseIcmsSt = TblConsVendaPedido("ValorBaseIcmsSt")
        IcmsSt = TblConsVendaPedido("ValorIcmsSt")
        BaseIcmsDevSt = TblConsVendaPedido("ValorBaseIcmsStDev")
        IcmsDevSt = TblConsVendaPedido("ValorIcmsStDev")
        VrServicos = TblConsVendaPedido("ValorServicos")
        VrIss = TblConsVendaPedido("Iss")
        ValorContabil = TblConsVendaPedido("ValorTotal")
        ValorTotal = TblConsVendaPedido("ValorTotal")
        ValorGlobal = TblConsVendaPedido("ValorMerc")
        TransfSaldoIcms = MVal(PFormat(TblConsVendaPedido("TransfSaldoIcms"), "9999999999#,####"))
        TipoMovimento = TblConsVendaPedido("TipoMovimentacao")
        Cfop = Replace(MNull(TblConsVendaPedido("Cfop")), ".", "")
        UsuarioCadastro = UsuarioOracle
        BloqueioFinal = ""
        GemsOk = ""
        ObservacaoFiscal = ""
        ObservacaoDecreto = ""
        INFComplementar = Left(MNull(TblConsVendaPedido("InfComplementar")), 150)
        '****************************************************************************************************************************
        SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_OBS_FISCAL" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(TblConsVendaPedido("ChaveRegistro"))
        Set TblConsVendaPedidoObs = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVendaPedidoObs.EOF) Then
            ObservacaoDecreto = "REF.NF:" + Nota + " " + Serie + "|" + MNull(TblConsVendaPedidoObs("ObsFiscal"))
        End If
        Set TblConsVendaPedidoObs = Nothing
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        FreteItem = ""
        DescontoItem = ""
        PesoLiquido = 0
        PesoBruto = 0
        Volume = 0
        Numero = 0
        '************************************************************************************************************************
        '********************************************* PARCELA 3 ****************************************************************
        '************************************************************************************************************************
        DataBaseFatura = Format(TblConsVendaPedido("Data"), "DD/MM/YYYY")
        FormaPgto = "00"
        Locais = "00"
        ParcelaCalcular = ""
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + CStr(TblConsVendaPedido("ChaveRegistro")) + "  SituaDocFiscal: " + PFormat(TblConsVendaPedido("SituaDocFiscal"), "##")
        DescricaoComplementar = ""
        DescricaoComplementarOk = ""
        If TblConsVendaPedido("SituaDocFiscal") = 6 Then
            COMPLEMENTO = "X"
        Else
            COMPLEMENTO = ""
        End If
        ConferidoOk = "X"
        FaturaOk = "X"
        EstoqueOk = "X"
        ReceberOk = "X"
        DuplicataOk = "X"
        If TblConsVendaPedido("Status") = "C" Then
            CanceladoOk = "X"
        Else
            If TblConsVendaPedido("Status") = "D" Then
                CanceladoOk = "D"
            Else
                CanceladoOk = ""
            End If
        End If
        SituacaoDocFiscal = PFormat(TblConsVendaPedido("SituaDocFiscal"), "##")
        '************************************************************************************************************************
        '********************************************* FISCAIS 5 ****************************************************************
        '************************************************************************************************************************
        FiscaisCalcular = ""
        RegFiscal = PFormat(TblConsVendaPedido("ChaveRegistro"), "##########")
        '************************************************************************************************************************
        '********************************************* COMISSAO 6 ***************************************************************
        '************************************************************************************************************************
        ComissaoCalcular = ""
        '************************************************************************************************************************
        '********************************************* SPED *********************************************************************
        '************************************************************************************************************************
        IndPgto = MNull(TblConsVendaPedido("Ind_Pagto"))
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        GnreValor = MNull(TblConsVendaPedido("GnreValor"))
        If MNull(TblConsVendaPedido("GnreData")) <> "" Then
           GnreData = MNull(TblConsVendaPedido("GnreData"))
        Else
           GnreData = "01/01/2000"
        End If
        If MNull(TblConsVendaPedido("GnrePagamento")) <> "" Then
           GnrePagamento = MNull(TblConsVendaPedido("GnrePagamento"))
        Else
           GnrePagamento = "01/01/2000"
        End If
        GnreDocumento = MNull(TblConsVendaPedido("GnreDocumento"))
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr(Cfop)
        Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
        If TblConsCfop.EOF Then
            If Cfop = "" Then Cfop = "EM BRANCO "
            Me.Hide
            Screen.MousePointer = 0
            MsgBox "NÃO CADASTRADO CFOP: " + Cfop + Chr(13) + "NOTA: " + Nota + " DATA: " + DataPedido, vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
            Set TblConsCfop = Nothing
        End If
        Set TblConsCfop = Nothing
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        If Mid(Cfop, 2) = "929" Then
            BaseIcms = 0
            Icms = 0
        End If
        '************************************************************************************************************************
        NCpo = 0
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "################" ' PEDIDOSREGISTRO
        NCpo = NCpo + 1: Cpo(NCpo) = "DataPedido": CpoTxt(NCpo) = DataPedido: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DataMovimento": CpoTxt(NCpo) = DataMovimento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "EntSai": CpoTxt(NCpo) = EntSai: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Condicao": CpoTxt(NCpo) = Condicao: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = Comissao: CpoMas(NCpo) = "99#.###"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmitidoOk": CpoTxt(NCpo) = EmitidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "BoletoOk": CpoTxt(NCpo) = BoletoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ChaveNfe ": CpoTxt(NCpo) = ChaveNfe: CpoMas(NCpo) = "A45"
        NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = Serie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "Nota": CpoTxt(NCpo) = Nota: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = ContabilCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Destinatario": CpoTxt(NCpo) = Destinatario: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Transportador": CpoTxt(NCpo) = Transportador: CpoMas(NCpo) = "#####-#/###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Placa": CpoTxt(NCpo) = Placa: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "Frete": CpoTxt(NCpo) = Frete: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = Associado: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocVinculo": CpoTxt(NCpo) = DocVinculo: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A20"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "OutrosDescontos": CpoTxt(NCpo) = OutrosDescontos: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = DespAces: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BasePis": CpoTxt(NCpo) = MVal(TblConsVendaPedido("BasePis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorPis": CpoTxt(NCpo) = MVal(TblConsVendaPedido("ValorPis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseCofins": CpoTxt(NCpo) = MVal(TblConsVendaPedido("BaseCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorCofins": CpoTxt(NCpo) = MVal(TblConsVendaPedido("ValorCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsSt": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsDevSt": CpoTxt(NCpo) = BaseIcmsDevSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevSt": CpoTxt(NCpo) = IcmsDevSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "VrServicos": CpoTxt(NCpo) = VrServicos: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "VrIss": CpoTxt(NCpo) = VrIss: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TransfSaldoIcms": CpoTxt(NCpo) = TransfSaldoIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorGlobal": CpoTxt(NCpo) = ValorGlobal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UCase(UsuarioCadastro): CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "BloqueioFinal": CpoTxt(NCpo) = BloqueioFinal: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GemsOk": CpoTxt(NCpo) = GemsOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoFiscal": CpoTxt(NCpo) = MChrDos(ObservacaoFiscal): CpoMas(NCpo) = "A4000"
        NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoDecreto": CpoTxt(NCpo) = Replace(MChrDos(ObservacaoDecreto), "'", ""): CpoMas(NCpo) = "A4000"
        NCpo = NCpo + 1: Cpo(NCpo) = "InfComplementar": CpoTxt(NCpo) = Replace(MChrDos(INFComplementar), "'", ""): CpoMas(NCpo) = "A4000"
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "PesoLiquido": CpoTxt(NCpo) = PesoLiquido: CpoMas(NCpo) = "99999999#.###"
        NCpo = NCpo + 1: Cpo(NCpo) = "PesoBruto": CpoTxt(NCpo) = PesoBruto: CpoMas(NCpo) = "99999999#.###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Volume": CpoTxt(NCpo) = Volume: CpoMas(NCpo) = "99999999#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Numero": CpoTxt(NCpo) = Numero: CpoMas(NCpo) = "999999#"
        '************************************************************************************************************************
        '********************************************* PARCELA 3 ****************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "DataBaseFatura": CpoTxt(NCpo) = DataBaseFatura: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "FormaPgto": CpoTxt(NCpo) = FormaPgto: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = Locais: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ParcelaCalcular": CpoTxt(NCpo) = ParcelaCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescricaoComplementar": CpoTxt(NCpo) = DescricaoComplementar: CpoMas(NCpo) = "A2048"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescricaoComplementarOk": CpoTxt(NCpo) = DescricaoComplementarOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Complemento": CpoTxt(NCpo) = COMPLEMENTO: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FaturaOk": CpoTxt(NCpo) = FaturaOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = ReceberOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DuplicataOk": CpoTxt(NCpo) = DuplicataOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CanceladoOk: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '********************************************* FISCAIS 5 ****************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = FiscaisCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "##########"
        '************************************************************************************************************************
        '********************************************* COMISSAO 6 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "ComissaoCalcular": CpoTxt(NCpo) = ComissaoCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '********************************************* SPED *********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "IndPgto": CpoTxt(NCpo) = IndPgto: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "SituacaoDocFiscal": CpoTxt(NCpo) = SituacaoDocFiscal: CpoMas(NCpo) = "##"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Cupom": CpoTxt(NCpo) = Cupom: CpoMas(NCpo) = "99999#"
        '****************************************************************************************************************************
        IncidePisCofins = TblConsVendaPedido("IncidePisCofins")
        If IncidePisCofins = "S" Then IncidePisCofins = "X" Else IncidePisCofins = ""
        NCpo = NCpo + 1: Cpo(NCpo) = "IncidePisCofins": CpoTxt(NCpo) = IncidePisCofins: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreValor": CpoTxt(NCpo) = GnreValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreData": CpoTxt(NCpo) = GnreData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnrePagamento": CpoTxt(NCpo) = GnrePagamento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreDocumento": CpoTxt(NCpo) = GnreDocumento: CpoMas(NCpo) = "A14"
        '****************************************************************************************************************************
        SQL = "INSERT INTO VendaPedido(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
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
        '****************************************************************************************************************************
        '*********************************************** FISCAIS ********************************************************************
        '****************************************************************************************************************************
        If MNull(CanceladoOk) = "" Then
        '****************************************************************************************************************************
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " VendaPedidoFiscais (" + Chr(13)
            SQL = SQL + "                     Registro," + Chr(13)
            SQL = SQL + "                     Aliquota," + Chr(13)
            SQL = SQL + "                     Cst," + Chr(13)
            SQL = SQL + "                     IcmsBase," + Chr(13)
            SQL = SQL + "                     ReducaoIcms," + Chr(13)
            SQL = SQL + "                     IcmsSt," + Chr(13)
            SQL = SQL + "                     IcmsIsento," + Chr(13)
            SQL = SQL + "                     IcmsOutras," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + "                     Aliquotasimples," + Chr(13)
            SQL = SQL + "                     IcmsBaseSimples," + Chr(13)
            SQL = SQL + "                     IcmsImpostoSimples," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + "                     IpiBase," + Chr(13)
            SQL = SQL + "                     IpiIsento," + Chr(13)
            SQL = SQL + "                     IpiOutras," + Chr(13)
            SQL = SQL + "                     IpiCredito," + Chr(13)
            SQL = SQL + "                     TipoMovimento," + Chr(13)
            SQL = SQL + "                     Cfop," + Chr(13)
            SQL = SQL + "                     Decreto," + Chr(13)
            SQL = SQL + "                     IcmsImposto," + Chr(13)
            SQL = SQL + "                     IpiImposto," + Chr(13)
            SQL = SQL + "                     PisBase," + Chr(13)
            SQL = SQL + "                     Pis," + Chr(13)
            SQL = SQL + "                     CofinsBase," + Chr(13)
            SQL = SQL + "                     Cofins" + Chr(13)
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                      'Registro
            If RegApur <> "0" Then
                If Mid(Cfop, 2) <> "929" Then
                    SQL = SQL + "  NVL(Aliquota,0)," + Chr(13)                            'Aliquota
                Else
                    SQL = SQL + "  0," + Chr(13)
                End If
            Else
                SQL = SQL + "  0," + Chr(13)
            End If
            SQL = SQL + "  NVL(CstIcms,'000')," + Chr(13)                            'Cst
            If RegApur <> "0" Then
                If Mid(Cfop, 2) <> "929" Then
                    SQL = SQL + "  NVL(IcmsBase,0)," + Chr(13)                          'IcmsBase
                Else
                    SQL = SQL + "  0," + Chr(13)
                End If
            Else
                SQL = SQL + "  0," + Chr(13)
            End If
            SQL = SQL + "  NVL(ValorReducao,0)," + Chr(13)                           'ReducaoIcms
            SQL = SQL + "  NVL(IcmsSt,0)," + Chr(13)
            SQL = SQL + "  NVL(IcmsIsento,0)," + Chr(13)
            SQL = SQL + "  NVL(IcmsOutras,0)," + Chr(13)
            '************************************************************************************************************************
            'Processo#00245615
            '************************************************************************************************************************
            If RegApur = "0" Then
                If Mid(Cfop, 2) <> "929" Then
                   SQL = SQL + "  NVL(Aliquota,0)," + Chr(13)                        'Aliquotasimples
                Else
                   SQL = SQL + "  0," + Chr(13)
                End If
                If Mid(Cfop, 2) <> "929" Then
                     SQL = SQL + "  NVL(IcmsBase,0)," + Chr(13)                      'IcmsBaseSimples
                Else
                     SQL = SQL + "  0," + Chr(13)
                End If
                If Mid(Cfop, 2) <> "929" Then
                     SQL = SQL + "  ROUND(NVL(IcmsBase,0) * NVL(Aliquota,0) / 100 , 2)," + Chr(13) 'IcmsImpostoSimples
                Else
                     SQL = SQL + "  0," + Chr(13)
                End If
            Else
                '************************************************************************************************************************
                SQL = SQL + "  0," + Chr(13)
                SQL = SQL + "  0," + Chr(13)
                SQL = SQL + "  0," + Chr(13)
                '************************************************************************************************************************
            End If
            '************************************************************************************************************************
            SQL = SQL + "  NVL(IpiBase,0)," + Chr(13)
            SQL = SQL + "  NVL(IpiIsento,0)," + Chr(13)
            SQL = SQL + "  NVL(IpiOutras,0)," + Chr(13)
            SQL = SQL + "  NVL(IpiCredito,0)," + Chr(13)
            SQL = SQL + " TRIM(TO_CHAR(TipoMovimentacao,'000'))," + Chr(13)
            SQL = SQL + " REPLACE(Cfop,'.','')," + Chr(13)
            SQL = SQL + " '0000'," + Chr(13)
            If RegApur <> "0" Then
                If Mid(Cfop, 2) <> "929" Then
                    SQL = SQL + "  ROUND(NVL(IcmsImposto,0),2)," + Chr(13)
                Else
                    SQL = SQL + "  0," + Chr(13)
                End If
            Else
                SQL = SQL + "  0," + Chr(13)
            End If
            SQL = SQL + "  NVL(IpiCredito,0)," + Chr(13)
            SQL = SQL + "  NVL(PisBase,0)," + Chr(13)
            SQL = SQL + "  NVL(Pis,0)," + Chr(13)
            SQL = SQL + "  NVL(CofinsBase,0)," + Chr(13)
            SQL = SQL + "  NVL(Cofins,0)" + Chr(13)
            SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_FISCAIS" + Link + Chr(13)
            SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
            SQL = SQL + " AND   Emissao = " + MSqlDat(TblConsVendaPedido("Data")) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " VendaPedidoFiscais (" + Chr(13)
            SQL = SQL + "                     Registro," + Chr(13)
            SQL = SQL + "                     Aliquota," + Chr(13)
            SQL = SQL + "                     Cst," + Chr(13)
            SQL = SQL + "                     IcmsBase," + Chr(13)
            SQL = SQL + "                     IcmsSt," + Chr(13)
            SQL = SQL + "                     IcmsIsento," + Chr(13)
            SQL = SQL + "                     IcmsOutras," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + "                     Aliquotasimples," + Chr(13)
            SQL = SQL + "                     IcmsBaseSimples," + Chr(13)
            SQL = SQL + "                     IcmsImpostoSimples," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + "                     IpiBase," + Chr(13)
            SQL = SQL + "                     IpiIsento," + Chr(13)
            SQL = SQL + "                     IpiOutras," + Chr(13)
            SQL = SQL + "                     IpiCredito," + Chr(13)
            SQL = SQL + "                     TipoMovimento," + Chr(13)
            SQL = SQL + "                     Cfop," + Chr(13)
            SQL = SQL + "                     Decreto," + Chr(13)
            SQL = SQL + "                     IcmsImposto," + Chr(13)
            SQL = SQL + "                     IpiImposto," + Chr(13)
            SQL = SQL + "                     PisBase," + Chr(13)
            SQL = SQL + "                     Pis," + Chr(13)
            SQL = SQL + "                     CofinsBase," + Chr(13)
            SQL = SQL + "                     Cofins" + Chr(13)
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  000," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + "  0," + Chr(13)                                                                         'Aliquotasimples
            SQL = SQL + "  0," + Chr(13)                                                                         'IcmsBaseSimples
            SQL = SQL + "  0," + Chr(13)                                                                         'IcmsImpostoSimples
            '************************************************************************************************************************
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + MSqlStr(PFormat(TipoMovimento, "###")) + "," + Chr(13)
            SQL = SQL + " '0000'," + Chr(13)
            SQL = SQL + " '0000'," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0" + Chr(13)
            SQL = SQL + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************************
        '*********************************************** SPEDOBS ********************************************************************
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VendaPedidoSpedObs (" + Chr(13)
        SQL = SQL + "                     Registro," + Chr(13)
        SQL = SQL + "                     CodAjuste," + Chr(13)
        SQL = SQL + "                     CodAjusteApur," + Chr(13)
        SQL = SQL + "                     DescrComplementar," + Chr(13)
        SQL = SQL + "                     Produto," + Chr(13)
        SQL = SQL + "                     BaseCalculoIcms," + Chr(13)
        SQL = SQL + "                     AliqIcms," + Chr(13)
        SQL = SQL + "                     Icms," + Chr(13)
        SQL = SQL + "                     Outros" + Chr(13)
        SQL = SQL + "                    )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                     'REGISTRO
        SQL = SQL + " V.CodAjuste_5_3" + "," + Chr(13)                                                          'CODAJUSTE
        SQL = SQL + " V.CodAjuste_5_1" + "," + Chr(13)                                                          'CODAJUSTEAPURACAO
        SQL = SQL + " V.DescrComplementar" + "," + Chr(13)                                                      'DESCRCOMPLEMENTAR
        SQL = SQL + " NULL AS Codigo," + Chr(13)                                                                'PRODUTO
        SQL = SQL + " V.Vl_Bc_Icms" + "," + Chr(13)                                                             'BASECALCULOICMS
        SQL = SQL + " V.Aliq_Icms" + "," + Chr(13)                                                              'ALIQICMS
        SQL = SQL + " V.Vl_Icms" + "," + Chr(13)                                                                'ICMS
        SQL = SQL + " V.Vl_Outros" + Chr(13)                                                                    'OUTROS
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_OBS_C197 " + Link + " V" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '*********************************************** ITEM ***********************************************************************
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VendaPedidoItem (" + Chr(13)
        SQL = SQL + "                  Registro," + Chr(13)
        SQL = SQL + "                  Sequencia," + Chr(13)
        SQL = SQL + "                  Produto," + Chr(13)
        SQL = SQL + "                  Quantidade," + Chr(13)
        SQL = SQL + "                  Unitario," + Chr(13)
        SQL = SQL + "                  Ipi," + Chr(13)
        SQL = SQL + "                  Icms," + Chr(13)
        SQL = SQL + "                  SegFrete," + Chr(13)
        SQL = SQL + "                  Desconto," + Chr(13)
        SQL = SQL + "                  BaseIpi," + Chr(13)
        SQL = SQL + "                  BaseIcms," + Chr(13)
        SQL = SQL + "                  ValorIcms," + Chr(13)
        SQL = SQL + "                  Reducao," + Chr(13)
        SQL = SQL + "                  Volume," + Chr(13)
        SQL = SQL + "                  Custo," + Chr(13)
        SQL = SQL + "                  Pedido," + Chr(13)
        SQL = SQL + "                  Nome," + Chr(13)
        SQL = SQL + "                  Unidade," + Chr(13)
        SQL = SQL + "                  Total," + Chr(13)
        SQL = SQL + "                  ValorGlobal," + Chr(13)
        SQL = SQL + "                  PisBase," + Chr(13)
        SQL = SQL + "                  Pis," + Chr(13)
        SQL = SQL + "                  CofinsBase," + Chr(13)
        SQL = SQL + "                  Cofins," + Chr(13)
        SQL = SQL + "                  Decreto," + Chr(13)
        SQL = SQL + "                  ValorIpi," + Chr(13)
        SQL = SQL + "                  CodOficial," + Chr(13)
        SQL = SQL + "                  Cfop," + Chr(13)
        SQL = SQL + "                  Cst," + Chr(13)
        SQL = SQL + "                  BaseSt," + Chr(13)
        SQL = SQL + "                  ValorSt," + Chr(13)
        SQL = SQL + "                  BaseIcmsSt," + Chr(13)
        SQL = SQL + "                  ValorIcmsSt," + Chr(13)
        SQL = SQL + "                  CstPis," + Chr(13)
        SQL = SQL + "                  CstCofins," + Chr(13)
        SQL = SQL + "                  CsTipi," + Chr(13)
        SQL = SQL + "                  AliquotaPis," + Chr(13)
        SQL = SQL + "                  AliquotaCofins," + Chr(13)
        SQL = SQL + "                  ValorIcms_St ," + Chr(13)
        SQL = SQL + "                  Valor_IPI ," + Chr(13)
       'DIFAL
        SQL = SQL + "                  IcmsDest ," + Chr(13)
        SQL = SQL + "                  IcmsRemet ," + Chr(13)
        SQL = SQL + "                  FECP ," + Chr(13)
       'DESONERAÇÃO
        SQL = SQL + "                  IcmsDeson ," + Chr(13)
        SQL = SQL + "                  MotivoIcmsDeson ," + Chr(13)
        SQL = SQL + "                  CodBeneficio ," + Chr(13)
       'DIFERIMENTO
        SQL = SQL + "                  ValorIcmsDiferido ," + Chr(13)
        SQL = SQL + "                  Diferimento ," + Chr(13)
        SQL = SQL + "                  ValorOutras" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(V.Sequencia,'0000'))," + Chr(13)                                                                                    'Sequencia
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                                                                                   'Produto
        SQL = SQL + " NVL(SUM(V.QtdEmb),0)AS Quantidade," + Chr(13)                                                                                    'Quantidade
        SQL = SQL + " NVL(SUM(V.Quantidade*Unitario)/SUM(DECODE(V.QtdEmb,0,1,V.QtdEmb)),0)AS Unitario," + Chr(13)                                      'Unitario
        SQL = SQL + " NVL(MAX(V.Ipi),0)AS Ipi," + Chr(13)                                                                                              'Ipi
        SQL = SQL + " NVL(MAX(V.Icms),0)AS Icms," + Chr(13)                                                                                            'Icms
        SQL = SQL + " Sum(NVL(SegFrete,0))AS SegFrete," + Chr(13)                                                                                      'SegFrete
        SQL = SQL + " NVL(SUM(V.Desconto),0)AS Desconto," + Chr(13)                                                                                    'Desconto
        SQL = SQL + " NVL(SUM(V.BaseIpi),0)AS BaseIpi," + Chr(13)                                                                                      'BaseIpi
        SQL = SQL + " NVL(SUM(V.BaseIcms),0)AS BaseIcms," + Chr(13)                                                                                    'BaseIcms
        SQL = SQL + " ROUND(NVL(SUM(V.ValorIcms),0),2)AS ValorIcms," + Chr(13)                                                                         'ValorIcms
        SQL = SQL + " NVL(SUM(V.Reducao),0)AS Reducao," + Chr(13)                                                                                      'Reducao
        SQL = SQL + " NVL(SUM(V.Volume),0)AS Volume," + Chr(13)                                                                                        'Volume
        SQL = SQL + " NVL(SUM(V.Custo),0)AS Custo," + Chr(13)                                                                                          'Custo
        SQL = SQL + " NVL(MAX(V.Pedido),0)AS Pedido," + Chr(13)                                                                                        'Pedido
        SQL = SQL + " SUBSTR(MAX(V.Nome),1,40)AS Nome," + Chr(13)                                                                                      'Nome
        SQL = SQL + " MAX(V.Unidade)AS Unidade," + Chr(13)                                                                                             'Unidade
        SQL = SQL + " NVL(SUM(V.CustoNotaTotal),0)AS Total," + Chr(13)                                                                                 'Total
        SQL = SQL + " NVL(SUM(V.ValorMerc),0)AS Total," + Chr(13)                                                                                      'ValorGlobal
        SQL = SQL + " NVL(SUM(V.PisBase),0)AS PisBase," + Chr(13)                                                                                      'PisBase
        SQL = SQL + " NVL(SUM(V.Pis),0)AS Pis," + Chr(13)                                                                                              'Pis
        SQL = SQL + " NVL(SUM(V.CofinsBase),0)AS CofinsBase," + Chr(13)                                                                                'CofinsBase
        SQL = SQL + " NVL(SUM(V.Cofins),0)AS Cofins," + Chr(13)                                                                                        'Cofins
        SQL = SQL + " NVL(MAX(V.Decreto),'0000')AS Decreto," + Chr(13)                                                                                      'Decreto
        SQL = SQL + " NVL(SUM(V.ValorIpi),0)AS ValorIpi," + Chr(13)                                                                                    'ValorIpi
        SQL = SQL + " P.Codigo," + Chr(13)                                                                                                             'CodOFicial
        SQL = SQL + " REPLACE(V.Cfop,'.','')" + "," + Chr(13)                                                                                          'Cfop
        SQL = SQL + " V.CstIcms" + "," + Chr(13)                                                                                                       'Cst
        SQL = SQL + " NVL(SUM(V.BaseSt),0)AS BaseSt," + Chr(13)                                                                                        'BaseSt
        SQL = SQL + " NVL(SUM(V.ValorSt),0)AS ValorSt," + Chr(13)                                                                                      'ValorSt
        SQL = SQL + " SUM(V.BaseIcmsSt)," + Chr(13)                                                                                                    'BaseIcmsSt
        SQL = SQL + " SUM(V.ValorIcmsSt)," + Chr(13)                                                                                                   'ValorIcmsSt
        SQL = SQL + " V.CstPis," + Chr(13)                                                                                                             'CstPis
        SQL = SQL + " V.CstCofins," + Chr(13)                                                                                                          'CstCofins
        SQL = SQL + " V.CsTipi," + Chr(13)                                                                                                             'CstIpi
        SQL = SQL + " V.AliqPis," + Chr(13)                                                                                                            'AliquotaPis
        SQL = SQL + " V.AliqCofins," + Chr(13)                                                                                                         'AliquotaCofins
        SQL = SQL + " V.ValorIcms_St," + Chr(13)                                                                                                       'ValorIcms_St
        SQL = SQL + " V.Valor_IPI," + Chr(13)                                                                                                          'Valor_Ipi
        'DIFAL
        SQL = SQL + " ROUND(NVL(SUM(V.Valor_Icms_Destino),0),2)," + Chr(13)                                                                            'IcmsDest
        SQL = SQL + " ROUND(NVL(SUM(V.Valor_Icms_Origem),0),2)," + Chr(13)                                                                             'IcmsRemet
        SQL = SQL + " ROUND(NVL(SUM(V.Valor_Fcp),0),2)," + Chr(13)                                                                                     'Fecp
        'DESONERAÇÃO
        SQL = SQL + " SUM(V.IcmsDeson)," + Chr(13)                                                                                                     'IcmsDeson
        SQL = SQL + " V.MotivoIcmsDeson," + Chr(13)                                                                                                    'MotivoIcmsDeson
        SQL = SQL + " V.CodBeneficio," + Chr(13)                                                                                                       'CodBeneficio
        'DIFERIMENTO
        SQL = SQL + " SUM(V.ValorIcmsDiferido)," + Chr(13)                                                                                             'ValorIcmsDiferido
        SQL = SQL + " NVL(MAX(V.Diferimento),0)," + Chr(13)                                                                                            'Diferimento
        SQL = SQL + " SUM(V.ValorOutras)" + Chr(13)
        
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VendasPedIdo_Produtos" + Link + "  V, CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        RegErro = RegFiscal
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND   INSTR(P.Referencia,'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND   Emissao = " + MSqlDat(TblConsVendaPedido("Data")) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + "          V.Sequencia," + Chr(13)
        SQL = SQL + "          P.Codigo," + Chr(13)
        SQL = SQL + "          V.Cfop," + Chr(13)
        SQL = SQL + "          V.CstIcms," + Chr(13)
        SQL = SQL + "          V.CstPis," + Chr(13)
        SQL = SQL + "          V.CstCofins," + Chr(13)
        SQL = SQL + "          V.CsTipi," + Chr(13)
        SQL = SQL + "          V.AliqPis," + Chr(13)
        SQL = SQL + "          V.AliqCofins," + Chr(13)
        SQL = SQL + "          V.ValorIcms_St," + Chr(13)
        SQL = SQL + "          V.Valor_IPI," + Chr(13)
        SQL = SQL + "          V.MotivoIcmsDeson," + Chr(13)
        SQL = SQL + "          V.CodBeneficio" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************************
       'SQL = " UPDATE VendaPedidoItem SET" + Chr(13)
       'SQL = SQL + " Icms = 0," + Chr(13)
       'SQL = SQL + " BaseIcms = 0," + Chr(13)
       'SQL = SQL + " Reducao = 0," + Chr(13)
       'SQL = SQL + " Cst = '060'," + Chr(13)
       'SQL = SQL + " ValorIcms = 0" + Chr(13)
       'SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
       'SQL = SQL + " AND SUBSTR(Cfop,2,3) = '411'" + Chr(13)
       'AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************************
        

       '****************************************************************************************************************************
       '*********************************************** SERV ***********************************************************************
       '****************************************************************************************************************************
            On Error Resume Next
            SQL = " INSERT INTO VendaPedidoServ (" + Chr(13)
            SQL = SQL + "                             Registro,  " + Chr(13)
            SQL = SQL + "                             Produto," + Chr(13)
            SQL = SQL + "                             Horas," + Chr(13)
            SQL = SQL + "                             Quantidade," + Chr(13)
            SQL = SQL + "                             Unitario," + Chr(13)
            SQL = SQL + "                             Total," + Chr(13)
            SQL = SQL + "                             Iss," + Chr(13)
            SQL = SQL + "                             Desconto," + Chr(13)
            SQL = SQL + "                             Custo," + Chr(13)
            SQL = SQL + "                             PisBase," + Chr(13)
            SQL = SQL + "                             Pis," + Chr(13)
            SQL = SQL + "                             CofinsBase," + Chr(13)
            SQL = SQL + "                             Cofins," + Chr(13)
            SQL = SQL + "                             Decreto," + Chr(13)
            SQL = SQL + "                             Descricao1," + Chr(13)
            SQL = SQL + "                             Descricao2," + Chr(13)
            SQL = SQL + "                             Descricao3," + Chr(13)
            SQL = SQL + "                             Descricao4" + Chr(13)
            SQL = SQL + "                       )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                            'Produto
            SQL = SQL + " NULL AS Horas," + Chr(13)                                                 'Horas
            SQL = SQL + " SUM(Nvl(V.Quantidade,0))  AS Quantidade," + Chr(13)                       'Quantidade
            SQL = SQL + " TRUNC(SUM(Nvl(V.Total,0)),4) / SUM(Nvl(V.Quantidade,0))  AS Unitario," + Chr(13)   'Unitario
            SQL = SQL + " TRUNC(SUM(Nvl(V.Total,0)),4) AS Total," + Chr(13)                         'Total
            SQL = SQL + " SUM(Nvl(V.Iss,0))  AS Iss," + Chr(13)                                     'Iss
            SQL = SQL + " SUM(Nvl(V.Desconto,0))  AS Desconto," + Chr(13)                           'Desconto
            SQL = SQL + "  0," + Chr(13)                                                            'Custo
            SQL = SQL + " SUM(Nvl(V.PisBase,0))  AS PisBase," + Chr(13)                             'PisBase
            SQL = SQL + " SUM(Nvl(V.Pis,0))  AS Pis," + Chr(13)                                     'Pis
            SQL = SQL + " SUM(Nvl(V.CofinsBase,0))  AS CofinsBase," + Chr(13)                       'CofinsBase
            SQL = SQL + " SUM(Nvl(V.Cofins,0))  AS Cofins," + Chr(13)                               'Cofins
            SQL = SQL + " '0000'," + Chr(13)                                                        'Decreto
            SQL = SQL + " V.Descricao1 AS Descricao1," + Chr(13)                                    'Descricao1
            SQL = SQL + " NULL AS Descricao2," + Chr(13)                                            'Descricao2
            SQL = SQL + " NULL AS Descricao3," + Chr(13)                                            'Descricao3
            SQL = SQL + " NULL AS Descricao4 " + Chr(13)                                            'Descricao4
            SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VendasPedIdo_SerVico" + Link + "  V, CadProduto P" + Chr(13)
            SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
            SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
            SQL = SQL + " AND   INSTR(P.Referencia,'FISCAL') = 0" + Chr(13)
            SQL = SQL + " GROUP BY P.Codigo, V.Descricao1" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            On Error GoTo 0
       '****************************************************************************************************************************
       
        '****************************************************************************************************************************
        '*********************************************** PARCELA ********************************************************************
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VendaPedidoParcela (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Ordem," + Chr(13)
        SQL = SQL + " Vencimento," + Chr(13)
        SQL = SQL + " Programacao," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " DescontoData," + Chr(13)
        SQL = SQL + " DescontoValor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Boleto," + Chr(13)
        SQL = SQL + " Duplicata," + Chr(13)
        SQL = SQL + " ReceberOk," + Chr(13)
        SQL = SQL + " Extenso1," + Chr(13)
        SQL = SQL + " Extenso2," + Chr(13)
        SQL = SQL + " Extenso3," + Chr(13)
        SQL = SQL + " Local)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " Trim(TO_CHAR(I.NUM_PARC,'00'))," + Chr(13)                                                'Ordem
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'Vencimento
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'Programacao
        SQL = SQL + " I.VL_PARC," + Chr(13)                                                                     'Valor
        SQL = SQL + " I.DT_VCTO," + Chr(13)                                                                     'DescontoData
        SQL = SQL + " 0," + Chr(13)                                                                             'DescontoValor
        SQL = SQL + " " + MSqlStr(Empresa) + "," + Chr(13)                                                      'Empresa
        SQL = SQL + " NULL," + Chr(13)                                                                          'BoletoROK
        SQL = SQL + " P.NUM_TIT," + Chr(13)                                                                     'Duplicata
        SQL = SQL + " NULL," + Chr(13)                                                                          'ReceberOk
        SQL = SQL + " NULL," + Chr(13)                                                                          'Extenso1
        SQL = SQL + " NULL," + Chr(13)                                                                          'Extenso2
        SQL = SQL + " NULL," + Chr(13)                                                                          'Extenso3
        SQL = SQL + " '01'" + Chr(13)                                                                           'Local
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_C140" + Link + " P, " + Chr(13)
        SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_C141" + Link + " I" + Chr(13)
        SQL = SQL + " WHERE P.CHAVEREGISTRO = I.CHAVEREGISTRO" + Chr(13)
        SQL = SQL + " AND   P.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '******************************************** EMPRESA SIMPLES NACIONAL ******************************************************
        '****************************************************************************************************************************
        If RegApur = "0" And SimplesCst090 <> "" Then
            '************************************************************************************************************************
            SQL = " UPDATE VendaPedidoItem SET" + Chr(13)
            SQL = SQL + " Icms = 0," + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " ValorIcms = 0," + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Icms <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaPedido SET" + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " Icms = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaPedidoFiscais SET" + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " IcmsOutras = IcmsBase," + Chr(13)
            SQL = SQL + " Aliquota = 0," + Chr(13)
            SQL = SQL + " IcmsBase = 0," + Chr(13)
            SQL = SQL + " IcmsImposto = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Aliquota <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
        End If
        '****************************************************************************************************************************
1000
        TblConsVendaPedido.MoveNext
    Wend
    Set TblConsVendaPedido = Nothing
    '****************************************************************************************************************************
    '*************************************************NUMERAÇÃO DAS NOTAS INUTILIZADAS ******************************************
    '****************************************************************************************************************************
991
    SQL = " INSERT INTO" + Chr(13)
    SQL = SQL + " NotaInutilizada (" + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " Serie," + Chr(13)
    SQL = SQL + " Nota)" + Chr(13)
    SQL = SQL + " SELECT TRIM(TO_CHAR(Loja, '00')) AS Loja, " + Chr(13)
    SQL = SQL + "        Data, " + Chr(13)
    SQL = SQL + "        Serie, " + Chr(13)
    SQL = SQL + "        NumeroNota " + Chr(13)
    SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_INUTILIZA" + Link + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Loja = " + MSqlNum(EmpresaBase) + Chr(13)
    SQL = SQL + " AND NumeroNota NOT IN (SELECT Nota FROM NotaInutilizada" + Chr(13)
    SQL = SQL + "                        WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                        AND Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If VerEstProc > 0 Then
        MsgBox "Existem notas que já foram processadas no estoque fiscal." + Chr(13) + "Ao importar o Movimento, AS notas serão excluidas do Estoque Fiscal," + Chr(13) + "sendo necessário o reprocesso após a importação que pode ser feita no caminho:" + Chr(13) + "Estoque Fiscal -> Movimentações", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Ecfs()
    '****************************************************************************************************************************
    Dim CpoTxt(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim Cpo(99) As Variant
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    SubVerEstProc
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM ContLancamento " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Origem = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND SUBSTR(Historico,1,5) = '(CMV)'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerCmv = TblCons(0)
    Set TblCons = Nothing
    If VerCmv <> 0 Then
        MsgBox "Existem Lançamentos de CMV na Contabilidade para esta Seleção." + Chr(13) + "Terá que ser Excluido para uma nova importação...", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If EmpresaUF = "RJ" Then
        '****************************************************************************************************************************
        SQL = " SELECT LPAD(Produto,8 ,' ') AS Produto" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "       SELECT DISTINCT DECODE (Codigo,9999999,'0',Codigo) AS Produto" + Chr(13)
        SQL = SQL + "       FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + "       WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "       AND   CodBeneficio IS NULL" + Chr(13)
        SQL = SQL + "       AND   Cancelamento = 0" + Chr(13)
        SQL = SQL + "       AND   SUBSTR(CstIcms,2,2) IN ('20','70')" + Chr(13)
        SQL = SQL + "       AND   Loja IN (SELECT Loja FROM VinculoEmpresa)" + Chr(13)
        SQL = SQL + "      ) A" + Chr(13)
        SQL = SQL + " ORDER BY LPAD(Produto,8 ,' ')"
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
            Arq = PastaLinner + "INCONSISTENCIA_CADASTRO.TXT"
            Open Arq For Output As #1
            Print #1, "PRODUTOS SEM COD.BENEFICIO ..."
            Print #1, "------------------------------"
            TblConsProd.MoveFirst
            Alin = 0
            While Not (TblConsProd.EOF)
                Print #1, TblConsProd("Produto"); "   ";
                Alin = Alin + 1
                If Alin = 3 Then Print #1,: Alin = 0
                TblConsProd.MoveNext
            Wend
            If Alin <> 3 Then Print #1,
            Print #1, "------------------------------"
            Close
            Screen.MousePointer = 0
            RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
            ImportacaoCancelada = True
            Exit Sub
        End If
        Set TblConsProd = Nothing
       End If
    
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or ListaChave.ListCount <> 0 Then
        SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsPagar " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsAplicacao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsServ " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsCaf " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstgemsSpedObs" + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('7','8')" + Chr(13)
        SQL = SQL + "                    AND   DocumentoEspecie = 'MR'" + Chr(13)
        SQL = SQL + "                    AND   Data  IN (SELECT Data FROM VendaEcf " + Chr(13)
        SQL = SQL + "                                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                                    AND   BloqueioFinal IS NULL" + Chr(13)

   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " DELETE VendaEcfFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfDist " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfProd " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfCupom " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfCupomItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfCupomNfce " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcf " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        SQL = SQL + " AND   BloqueioFinal IS NULL" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    'SEQUENCE - VENDAECF
    '****************************************************************************************************************************
    Sequence = UCase("" + UsuarioOracle + ".Seq_VendaEcf" + EmpresaBase)
    '****************************************************************************************************************************
    If SequenceExiste(Sequence) = False Then
        '************************************************************************************************************************
        SQL = "SELECT MAX(Registro) FROM VendaEcf " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Inicio = MVal(Mid(TblCons(0), 3)) + 1
        Fim = 999999
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT BY 1 START WITH " + CStr(Val(Inicio)) + " CACHE 1000 MAXVALUE " + CStr(Val(Fim)) + " MINVALUE " + CStr(Inicio) + " CYCLE ORDER"
            CriaObjeto (SQL)
        End If
        '************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT 1 MINVALUE " + CStr(Inicio) + " MAXVALUE " + CStr(Val(Fim)) + " START " + CStr(Val(Inicio)) + " CYCLE"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + CStr(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   TRIM(TO_CHAR(NVL(ChaveRegistro,0),'0000000000'))" + Chr(13)
    SQL = SQL + "                      NOT IN (" + Chr(13)
    SQL = SQL + "                              SELECT RegFiscal FROM VendaEcf " + Chr(13)
    SQL = SQL + "                              WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                              AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                              AND   RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                              )" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
           Else
              SQL = SQL + "      OR ChaveRegistro = " + MSqlNum(ListaChave.List(A)) + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************

    SQL = SQL + " ORDER BY Data,ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
        Termometro.Visible = True
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsVendaEcf.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
        End If
        If UsuarioBanco = "PG" Then
            SQL = " SELECT NEXTVAL(" + MSqlStr(Sequence) + ") AS Reg"
        End If
        Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
        Registro = EmpresaBase + PFormat(TblVendaEcf("Reg"), "######")
        Set TblVendaEcf = Nothing
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        Data = Format(TblConsVendaEcf("Data"), "DD/MM/YYYY")
        Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblConsVendaEcf("Empresa")), "####"), "Emp"), "##")
        Ecf = PFormat(TblConsVendaEcf("Ecf"), "###")
        Inicial = PFormat(TblConsVendaEcf("NumeracaoInicial"), "#########")
        Final = PFormat(TblConsVendaEcf("NumeracaoFinal"), "#########")
        RegFiscal = PFormat(TblConsVendaEcf("ChaveRegistro"), "##########")
        Icms = MNull(TblConsVendaEcf("ValorIcms"))
        Cancelado = MNull(TblConsVendaEcf("ValorVcancelamentos"))
        Desconto = 0
        DescontoRateio = MNull(TblConsVendaEcf("Desconto"))
        BaseIcms = MNull(TblConsVendaEcf("BaseIcms"))
        BaseIcmsSt = MNull(TblConsVendaEcf("ValorBaseIcmsSt"))
        IcmsSt = MNull(TblConsVendaEcf("ValorIcmsSt"))
        ValorContabil = MNull(TblConsVendaEcf("ValorContabil"))
        ValorTotal = MNull(TblConsVendaEcf("ValorTotal"))
        Associado = "0000"
        Comissao = 0
        ValorGlobal = MNull(TblConsVendaEcf("ValorTotal"))
        TipoMovimento = PFormat(TblConsVendaEcf("TipoMovimentacao"), "###")
        Cfop = PFormat(TblConsVendaEcf("Cfop"), "####")
        UsuarioCadastro = UsuarioOracle
        SQL = "SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_MAPARESUMO" + Link + Chr(13)
        SQL = SQL + " WHERE CHAVE = " + PFormat(TblConsVendaEcf("ChaveRegistro"), "##########")
        Set TblConsMaparesumo = AbreTabela.SqlSELECT(SQL)
        If TblConsMaparesumo.EOF Then
            MsgBox "Não existe dados do Resumo da Ecf" + Chr(13) + "Empresa:" + Empresa + " Ecf:" + Ecf + " Data:" + Data + Chr(13) + "    Chave Registro " + PFormat(TblConsVendaEcf("ChaveRegistro"), "##########") + Chr(13) + Chr(13) + "Verifique e corrija no SUPERUS !!!", vbCritical, "Atenção !!!"
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
        End If
        Contador = PFormat(TblConsMaparesumo("Cro"), "###")
        ContadorZ = PFormat(TblConsMaparesumo("Num_Coo_Fin"), "######")
        ContadorOrdem = PFormat(TblConsMaparesumo("Crz"), "######")
        '************************************************************************************************************************
        GtFinal = MNull(TblConsMaparesumo("GT_Fin"))
        '************************************************************************************************************************
        VendaBruta = MNull(TblConsMaparesumo("Vl_Brt"))
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        '********************************************* FISCAIS 3 ****************************************************************
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + CStr(TblConsVendaEcf("ChaveRegistro"))
        ConferidoOk = "X"
        GerencialOk = ""
        GemsOk = ""
        CanceladoOk = ""
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr(Cfop)
        Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
        If TblConsCfop.EOF Then
            Me.Hide
            Screen.MousePointer = 0
            MsgBox "NÃO CADASTRADO CFOP : " + Cfop + Chr(13) + "CHAVE REGISTRO : " + RegFiscal, vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
            Set TblConsCfop = Nothing
        End If
        Set TblConsCfop = Nothing
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        NCpo = 0
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ecf": CpoTxt(NCpo) = Ecf: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Inicial": CpoTxt(NCpo) = Inicial: CpoMas(NCpo) = "#########"
        NCpo = NCpo + 1: Cpo(NCpo) = "Final": CpoTxt(NCpo) = Final: CpoMas(NCpo) = "#########"
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "##########"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cancelado": CpoTxt(NCpo) = Cancelado: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoRateio": CpoTxt(NCpo) = DescontoRateio: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "9999999999999999#.##"
        
        NCpo = NCpo + 1: Cpo(NCpo) = "BasePis": CpoTxt(NCpo) = MVal(TblConsVendaEcf("BasePis")): CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorPis": CpoTxt(NCpo) = MVal(TblConsVendaEcf("ValorPis")): CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseCofins": CpoTxt(NCpo) = MVal(TblConsVendaEcf("BaseCofins")): CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorCofins": CpoTxt(NCpo) = MVal(TblConsVendaEcf("ValorCofins")): CpoMas(NCpo) = "9999999999999999#.##"

        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsSt": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = Associado: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = Comissao: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorGlobal": CpoTxt(NCpo) = ValorGlobal: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "Contador": CpoTxt(NCpo) = Contador: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContadorZ": CpoTxt(NCpo) = ContadorZ: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContadorOrdem": CpoTxt(NCpo) = ContadorOrdem: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "GTFinal": CpoTxt(NCpo) = GtFinal: CpoMas(NCpo) = "9999999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "VendaBruta": CpoTxt(NCpo) = VendaBruta: CpoMas(NCpo) = "9999999999999999#.##"
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        '********************************************* FISCAIS 3 ****************************************************************
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GerencialOk": CpoTxt(NCpo) = GerencialOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GemsOK": CpoTxt(NCpo) = GemsOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CanceladoOk: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaEcf(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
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
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFFISCAIS (" + Chr(13)
        SQL = SQL + "                     REGISTRO," + Chr(13)
        SQL = SQL + "                     ALIQUOTA," + Chr(13)
        SQL = SQL + "                     CST," + Chr(13)
        SQL = SQL + "                     ICMSBASE," + Chr(13)
        SQL = SQL + "                     ICMSST," + Chr(13)
        SQL = SQL + "                     ICMSIsento," + Chr(13)
        SQL = SQL + "                     ICMSOutras," + Chr(13)
        SQL = SQL + "                     IPIBASE," + Chr(13)
        SQL = SQL + "                     IPIIsento," + Chr(13)
        SQL = SQL + "                     IPIOutras," + Chr(13)
        SQL = SQL + "                     IPICREDITO," + Chr(13)
        SQL = SQL + "                     TipoMovimento," + Chr(13)
        SQL = SQL + "                     CFOP," + Chr(13)
        SQL = SQL + "                     DECRETO," + Chr(13)
        SQL = SQL + "                     ICMSImposto," + Chr(13)
        SQL = SQL + "                     IPIImposto," + Chr(13)
        SQL = SQL + "                     PISBASE," + Chr(13)
        SQL = SQL + "                     PIS," + Chr(13)
        SQL = SQL + "                     COFINSBASE," + Chr(13)
        SQL = SQL + "                     COFINS"
        SQL = SQL + "                    )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " NVL(ALIQUOTA,0)," + Chr(13)
        SQL = SQL + " NVL(CST_ICMS,'000')," + Chr(13)
        SQL = SQL + " NVL(ICMSBASE,0)," + Chr(13)
        SQL = SQL + " NVL(ICMSST,0)," + Chr(13)
        SQL = SQL + " NVL(ICMSIsento,0)," + Chr(13)
        SQL = SQL + " NVL(ICMSOutras,0)," + Chr(13)
        SQL = SQL + " NVL(IPIBASE,0)," + Chr(13)
        SQL = SQL + " NVL(IPIIsento,0)," + Chr(13)
        SQL = SQL + " NVL(IPIOutras,0)," + Chr(13)
        SQL = SQL + " NVL(IPICREDITO,0)," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(TIPOMOVIMENTACAO,'000'))," + Chr(13)
        SQL = SQL + " REPLACE(CFOP,'.','')," + Chr(13)
        SQL = SQL + " '0000'," + Chr(13)
        SQL = SQL + " NVL(ICMSImposto,0)," + Chr(13)
        SQL = SQL + " NVL(IPIImposto,0)," + Chr(13)
        SQL = SQL + " NVL(PISBASE,0)," + Chr(13)
        SQL = SQL + " NVL(PIS,0)," + Chr(13)
        SQL = SQL + " NVL(COFINSBASE,0)," + Chr(13)
        SQL = SQL + " NVL(COFINS,0)" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_FISCAIS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " SELECT DISTINCT DECODE (CODIGO,9999999,0,CODIGO) AS PRODUTO" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " GROUP BY CODIGO" + Chr(13)
        SQL = SQL + " MINUS " + Chr(13)
        SQL = SQL + " SELECT TO_NUMBER(Referencia) FROM CadProduto" + Chr(13)
        SQL = SQL + " WHERE  INSTR(Referencia,'FISCAL') = 0" + Chr(13)
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
            Ms = "PRODUTOS NÃO CADASTRADOS" + Chr(13)
            TblConsProd.MoveFirst
            While Not (TblConsProd.EOF)
                Codigo = MVal(TblConsProd("Produto"))
                Ms = Ms + Chr(13) + "COD.LINNER  :" + PFormat(Codigo, "#####-#") + Chr(13)
                Ms = Ms + "REF.SUPERUS :" + PFormat(Codigo, "###############") + Chr(13)
                TblConsProd.MoveNext
            Wend
            Screen.MousePointer = 0
            MsgBox Ms + Chr(13) + "CHAVE REGISTRO : " + RegFiscal, vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            ImportacaoCancelada = True: Exit Sub
            GoTo 1000
        End If
        '****************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " Tipo AS Tipo," + Chr(13)
        SQL = SQL + " NVL(SUM(DESCONTO),0) AS DESCONTO," + Chr(13)
        SQL = SQL + " NVL(SUM(UNITARIO),0) AS UNITARIO," + Chr(13)
        SQL = SQL + " NVL(SUM(BASEICMS),0) AS BASEICMS," + Chr(13)
        SQL = SQL + " NVL(SUM(REDUCAO),0) AS REDUCAO," + Chr(13)
        SQL = SQL + " NVL(SUM(CUSTO),0) AS CUSTO," + Chr(13)
        SQL = SQL + " NVL(SUM(TOTAL),0) AS TOTAL," + Chr(13)
        SQL = SQL + " NVL(SUM(PISBASE),0) AS PISBASE," + Chr(13)
        SQL = SQL + " NVL(MAX(PIS),0) AS PIS," + Chr(13)
        SQL = SQL + " NVL(SUM(COFINSBASE),0) AS COFINSBASE," + Chr(13)
        SQL = SQL + " NVL(MAX(COFINS),0) AS COFINS," + Chr(13)
        SQL = SQL + " MAX(DECRETO) AS DECRETO"
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND Situacao <> 'C'" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " Tipo" + Chr(13)
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
           TblConsProd.MoveFirst
           While Not (TblConsProd.EOF)
                    If TblConsProd("Tipo") <> "CANC" Then
                    If TblConsProd("Tipo") = "ISENT" Then Produto = MSqlStr("30000-4"): Des = "ISENTAS": Icms = 0: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 18 Then Produto = MSqlStr("30001-2"): Des = "ALIQUOTA 18.00 %": Icms = 18: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 7 Then Produto = MSqlStr("30002-0"): Des = "ALIQUOTA 7.00 %": Icms = 7: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 12 Then Produto = MSqlStr("30003-9"): Des = "ALIQUOTA 12.00 %": Icms = 12: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 25 Then Produto = MSqlStr("30004-7"): Des = "ALIQUOTA 25.00 %": Icms = 25: GoTo 500
                    If MVal(TblConsProd("Tipo")) = ST Then Produto = MSqlStr("30005-5"): Des = "SUBST.TRIBUT.": Icms = 0: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 2.16 Then Produto = MSqlStr("30006-3"): Des = "ALIQUOTA 2.16 %": Icms = 2.16: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 3.1 Then Produto = MSqlStr("30007-1"): Des = "ALIQUOTA 3.10 %": Icms = 3.1: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 8.4 Then Produto = MSqlStr("30008-0"): Des = "ALIQUOTA 8.40 %": Icms = 8.4: GoTo 500
                    If TblConsProd("Tipo") = "ISENT" Then Produto = MSqlStr("30009-8"): Des = "OUTRAS": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "G" Then Produto = MSqlStr("30010-1"): Des = "OUTRAS": Icms = 0: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 8 Then Produto = MSqlStr("30011-0"): Des = "ALIQUOTA 8.00 %": Icms = 8: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 13 Then Produto = MSqlStr("30012-8"): Des = "ALIQUOTA 13.00 %": Icms = 13: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 19 Then Produto = MSqlStr("30013-6"): Des = "ALIQUOTA 19.00 %": Icms = 19: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 26 Then Produto = MSqlStr("30014-4"): Des = "ALIQUOTA 26.00 %": Icms = 26: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 3 Then Produto = MSqlStr("30015-2"): Des = "ALIQUOTA 3.00 %": Icms = 3: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 9 Then Produto = MSqlStr("30016-0"): Des = "ALIQUOTA 9.00 %": Icms = 9: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 17 Then Produto = MSqlStr("30017-9"): Des = "ALIQUOTA 17.00 %": Icms = 17: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 27 Then Produto = MSqlStr("30018-7"): Des = "ALIQUOTA 27.00 %": Icms = 27: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 11 Then Produto = MSqlStr("30019-0"): Des = "ALIQUOTA 11.00 %": Icms = 11: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 11.9 Then Produto = MSqlStr("30019-5"): Des = "ALIQUOTA 11.90 %": Icms = 11.9: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 12.71 Then Produto = MSqlStr("30020-9"): Des = "ALIQUOTA 12.71 %": Icms = 12.71: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 7.41 Then Produto = MSqlStr("30021-7"): Des = "ALIQUOTA 7.41 %": Icms = 7.41: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 29 Then Produto = MSqlStr("30022-5"): Des = "ALIQUOTA 29.00 %": Icms = 29: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 35 Then Produto = MSqlStr("30023-3"): Des = "ALIQUOTA 35.00 %": Icms = 35: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 21 Then Produto = MSqlStr("30024-1"): Des = "ALIQUOTA 21.00 %": Icms = 21: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 20 Then Produto = MSqlStr("30025-0"): Des = "ALIQUOTA 20.00 %": Icms = 20: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 5.6 Then Produto = MSqlStr("30026-8"): Des = "ALIQUOTA 5.60 %": Icms = 5.6: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 14 Then Produto = MSqlStr("30027-6"): Des = "ALIQUOTA 14.00 %": Icms = 14: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 38 Then Produto = MSqlStr("30028-4"): Des = "ALIQUOTA 38.00 %": Icms = 38: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 18.9 Then Produto = MSqlStr("30029-9"): Des = "ALIQUOTA 18.90 %": Icms = 18.9: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 3.6 Then Produto = MSqlStr("30030-6"): Des = "ALIQUOTA 3.60 %": Icms = 3.6: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 3.2 Then Produto = MSqlStr("30031-4"): Des = "ALIQUOTA 3.20 %": Icms = 3.2: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 37 Then Produto = MSqlStr("30032-2"): Des = "ALIQUOTA 37.00 %": Icms = 37: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 23 Then Produto = MSqlStr("30033-0"): Des = "ALIQUOTA 23.00 %": Icms = 23: GoTo 500
                    If Left(TblConsProd("Tipo"), 1) = "N" Then Produto = MSqlStr("30034-9"): Des = "NÃO TRIB": Icms = 0: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 4.5 Then Produto = MSqlStr("30035-7"): Des = "ALIQUOTA 4.50 %": Icms = 4.5: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 17.5 Then Produto = MSqlStr("30036-5"): Des = "ALIQUOTA 17.50 %": Icms = 17.5: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 41 Then Produto = MSqlStr("30037-3"): Des = "ALIQUOTA 41.00 %": Icms = 41: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 5 Then Produto = MSqlStr("30038-1"): Des = "ALIQUOTA 5.00 %": Icms = 5: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 8.8 Then Produto = MSqlStr("30039-0"): Des = "ALIQUOTA 8.80 %": Icms = 8.8: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 4 Then Produto = MSqlStr("30040-3"): Des = "ALIQUOTA 4.00 %": Icms = 4: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 39 Then Produto = MSqlStr("30041-1"): Des = "ALIQUOTA 39.00 %": Icms = 39: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 10.8 Then Produto = MSqlStr("30042-0"): Des = "ALIQUOTA 10.80 %": Icms = 10.8: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 10 Then Produto = MSqlStr("30043-8"): Des = "ALIQUOTA 10.00 %": Icms = 10: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 12.6 Then Produto = MSqlStr("30044-6"): Des = "ALIQUOTA 12.60 %": Icms = 12.6: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 4.14 Then Produto = MSqlStr("30045-4"): Des = "ALIQUOTA 4.14 %": Icms = 4.14: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 4.7 Then Produto = MSqlStr("30046-2"): Des = "ALIQUOTA 4.70 %": Icms = 4.7: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 9.4 Then Produto = MSqlStr("30047-0"): Des = "ALIQUOTA 9.40 %": Icms = 9.4: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 13.3 Then Produto = MSqlStr("30048-9"): Des = "ALIQUOTA 13.3 %": Icms = 13.3: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 19.5 Then Produto = MSqlStr("30049-7"): Des = "ALIQUOTA 19.5 %": Icms = 19.5: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 5.5 Then Produto = MSqlStr("30050-0"): Des = "ALIQUOTA 5.5 %": Icms = 17.5: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 4.2 Then Produto = MSqlStr("30051-9"): Des = "ALIQUOTA 4.2 %": Icms = 4.2: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 11.2 Then Produto = MSqlStr("30052-7"): Des = "ALIQUOTA 11.2 %": Icms = 11.2: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 3.69 Then Produto = MSqlStr("30053-5"): Des = "ALIQUOTA 3.69 %": Icms = 3.69: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 9.14 Then Produto = MSqlStr("30054-3"): Des = "ALIQUOTA 9.14 %": Icms = 9.14: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 0.95 Then Produto = MSqlStr("30055-1"): Des = "ALIQUOTA 0.95 %": Icms = 0.95: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 2.72 Then Produto = MSqlStr("30056-0"): Des = "ALIQUOTA 2.72 %": Icms = 2.72: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 3.68 Then Produto = MSqlStr("30057-8"): Des = "ALIQUOTA 3.68 %": Icms = 3.68: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 10.5 Then Produto = MSqlStr("30058-6"): Des = "ALIQUOTA 10.50 %": Icms = 10.5: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 3.74 Then Produto = MSqlStr("30059-4"): Des = "ALIQUOTA 3.74 %": Icms = 3.74: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 3.87 Then Produto = MSqlStr("30060-8"): Des = "ALIQUOTA 3.87 %": Icms = 3.87: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 2.62 Then Produto = MSqlStr("30061-6"): Des = "ALIQUOTA 2.62 %": Icms = 2.62: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 4.01 Then Produto = MSqlStr("30062-4"): Des = "ALIQUOTA 4.01 %": Icms = 4.01: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 2# Then Produto = MSqlStr("30063-2"): Des = "ALIQUOTA 2.00 %": Icms = 2#: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 4.4 Then Produto = MSqlStr("30064-0"): Des = "ALIQUOTA 4.40 %": Icms = 4.4: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 31 Then Produto = MSqlStr("30065-9"): Des = "ALIQUOTA 31.00 %": Icms = 31: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 30.76 Then Produto = MSqlStr("30066-7"): Des = "ALIQUOTA 30.76 %": Icms = 30.76: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 13.33 Then Produto = MSqlStr("30067-5"): Des = "ALIQUOTA 13.33 %": Icms = 13.33: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 25.62 Then Produto = MSqlStr("30068-3"): Des = "ALIQUOTA 25.62 %": Icms = 25.62: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 11.7 Then Produto = MSqlStr("30069-1"): Des = "ALIQUOTA 11.70 %": Icms = 11.7: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 1.43 Then Produto = MSqlStr("30070-5"): Des = "ALIQUOTA 1.43 %": Icms = 1.43: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 30 Then Produto = MSqlStr("30071-3"): Des = "ALIQUOTA 30.00 %": Icms = 30#: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 4.51 Then Produto = MSqlStr("30072-1"): Des = "ALIQUOTA 4.51 %": Icms = 4.51: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 3.98 Then Produto = MSqlStr("30073-0"): Des = "ALIQUOTA 3.98 %": Icms = 3.98: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 20.5 Then Produto = MSqlStr("30074-8"): Des = "ALIQUOTA 20.50 %": Icms = 20.5: GoTo 500
                    If MVal(TblConsProd("Tipo")) = 15 Then Produto = MSqlStr("30075-6"): Des = "ALIQUOTA 15.00 %": Icms = 15: GoTo 500
                    Me.Hide
                    MsgBox "ALIQUOTA NÃO DEFINIDA : " + MNull(TblConsProd("Tipo")) + Chr(13) + "CHAVE REGISTRO : " + RegFiscal, vbExclamation, "Atenção !!!"
                    Me.Show: DoEvents
                    ImportacaoCancelada = True: Exit Sub
                    GoTo 600
500
                    SQL = "SELECT 1 FROM VENDAECFITEM WHERE REGISTRO = " + MSqlStr(Registro) + Chr(13)
                    SQL = SQL + "AND PRODUTO = " + Produto
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        SQL = " INSERT INTO" + Chr(13)
                        SQL = SQL + " VENDAECFITEM (" + Chr(13)
                        SQL = SQL + "                  REGISTRO," + Chr(13)
                        SQL = SQL + "                  SEQUENCIA," + Chr(13)
                        SQL = SQL + "                  PRODUTO," + Chr(13)
                        SQL = SQL + "                  QUANTIDADE," + Chr(13)
                        SQL = SQL + "                  UNITARIO," + Chr(13)
                        SQL = SQL + "                  ICMS," + Chr(13)
                        SQL = SQL + "                  DESCONTO," + Chr(13)
                        SQL = SQL + "                  BASEICMS," + Chr(13)
                        SQL = SQL + "                  REDUCAO," + Chr(13)
                        SQL = SQL + "                  CUSTO," + Chr(13)
                        SQL = SQL + "                  NOME," + Chr(13)
                        SQL = SQL + "                  UNIDADE," + Chr(13)
                        SQL = SQL + "                  TOTAL," + Chr(13)
                        SQL = SQL + "                  PISBASE," + Chr(13)
                        SQL = SQL + "                  PIS," + Chr(13)
                        SQL = SQL + "                  COFINSBASE," + Chr(13)
                        SQL = SQL + "                  COFINS," + Chr(13)
                        SQL = SQL + "                  DECRETO)" + Chr(13)
                        SQL = SQL + " VALUES(" + Chr(13)
                        SQL = SQL + " " + MSqlStr(Registro) + " ," + Chr(13)                                                                               'REGISTRO
                        SQL = SQL + " '00'," + Chr(13) 'SEQUENCIA
                        SQL = SQL + " " + Produto + "," + Chr(13)
                        SQL = SQL + MSqlNum("1") + "," + Chr(13)                                                                                            'QUANTIDADE
                        SQL = SQL + MSqlNum(TblConsProd("Total")) + "," + Chr(13)                                                                           'UNITARIO
                        SQL = SQL + MSqlNum(Icms) + "," + Chr(13)                                                                                           'ICMS
                        SQL = SQL + MSqlNum(TblConsProd("Desconto")) + "," + Chr(13)                                                                        'DESCONTO
                        SQL = SQL + MSqlNum(TblConsProd("BaseIcms")) + "," + Chr(13)                                                                        'BASEICMS
                        SQL = SQL + MSqlNum(TblConsProd("Reducao")) + "," + Chr(13)                                                                         'REDUCAO
                        SQL = SQL + MSqlNum(TblConsProd("Custo")) + "," + Chr(13)                                                                           'CUSTO
                        SQL = SQL + MSqlStr(Des) + "," + Chr(13)                                                                                            'NOME
                        SQL = SQL + MSqlStr("UN") + "," + Chr(13)                                                                                           'UNIDADE
                        SQL = SQL + MSqlNum(TblConsProd("Total")) + "," + Chr(13)                                                                           'TOTAL
                        SQL = SQL + MSqlNum(TblConsProd("PisBase")) + "," + Chr(13)                                                                         'PISBASE
                        SQL = SQL + MSqlNum(TblConsProd("Pis")) + "," + Chr(13)                                                                             'PIS
                        SQL = SQL + MSqlNum(TblConsProd("CofinsBase")) + "," + Chr(13)                                                                      'COFINSBASE
                        SQL = SQL + MSqlNum(TblConsProd("Cofins")) + "," + Chr(13)                                                                          'COFINS
                        SQL = SQL + MSqlNum(TblConsProd("Decreto")) + ")" + Chr(13)                                                                         'DECRETO
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = "UPDATE VENDAECFITEM SET "
                        SQL = SQL + "DESCONTO = DESCONTO + " + MSqlNum(TblConsProd("Desconto")) + "," + Chr(13)                                              'DESCONTO
                        SQL = SQL + "BASEICMS = BASEICMS + " + MSqlNum(TblConsProd("BaseIcms")) + "," + Chr(13)                                              'BASEICMS
                        SQL = SQL + "Reducao = Reducao +" + MSqlNum(TblConsProd("Reducao")) + "," + Chr(13)                                                  'REDUCAO
                        SQL = SQL + "Custo = Custo +" + MSqlNum(TblConsProd("Custo")) + "," + Chr(13)                                                        'CUSTO
                        SQL = SQL + "Total = Total +" + MSqlNum(TblConsProd("Total")) + "," + Chr(13)                                                        'TOTAL
                        SQL = SQL + "PisBase = PisBase +" + MSqlNum(TblConsProd("PisBase")) + "," + Chr(13)                                                  'PISBASE
                        SQL = SQL + "Pis = Pis + " + MSqlNum(TblConsProd("Pis")) + "," + Chr(13)                                                             'PIS
                        SQL = SQL + "CofinsBase = CofinsBase +" + MSqlNum(TblConsProd("CofinsBase")) + "," + Chr(13)                                         'COFINSBASE
                        SQL = SQL + "Cofins = Cofins +" + MSqlNum(TblConsProd("Cofins")) + "," + Chr(13)                                                     'COFINS
                        SQL = SQL + "Unitario = Unitario +" + MSqlNum(TblConsProd("Unitario")) + Chr(13)                                                     'UNITARIO
                        SQL = SQL + "WHERE PRODUTO = " + AspTip + "30000-4" + AspTip
                        SQL = SQL + "AND REGISTRO = " + MSqlStr(Registro) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    End If
600
                End If
                TblConsProd.MoveNext
            Wend
        End If
        Set TblConsProd = Nothing
       '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFPROD (" + Chr(13)
        SQL = SQL + "                  REGISTRO," + Chr(13)
        SQL = SQL + "                  PRODUTO," + Chr(13)
        SQL = SQL + "                  QUANTIDADE," + Chr(13)
        SQL = SQL + "                  UNITARIO," + Chr(13)
        SQL = SQL + "                  TOTAL)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "AS REGISTRO," + Chr(13)
        SQL = SQL + " DECODE (V.CODIGO,9999999,'00000-0',P.Codigo) AS PRODUTO," + Chr(13)
        SQL = SQL + " NVL(SUM(V.QUANTIDADE),0) AS QUANTIDADE," + Chr(13)
        SQL = SQL + " ROUND(NVL(SUM(V.QUANTIDADE * UNITARIO) / SUM(QUANTIDADE),0),4) AS UNITARIO," + Chr(13)
        SQL = SQL + " NVL(SUM(V.TOTAL),0) AS TOTAL"
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + "  V, CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND   INSTR(P.Referencia,'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND   V.TOTAL > " + MSqlNum("0") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " DECODE (V.CODIGO,9999999,'00000-0',P.Codigo)"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '********************************************* VENDAECFCUPOM ************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFCUPOM (" + Chr(13)
        SQL = SQL + "                  Registro," + Chr(13)
        SQL = SQL + "                  CUPOM," + Chr(13)
        SQL = SQL + "                  SITUACAO," + Chr(13)
        SQL = SQL + "                  CPFCNPJ," + Chr(13)
        SQL = SQL + "                  Total," + Chr(13)
        SQL = SQL + "                  ACRESCIMO," + Chr(13)
        SQL = SQL + "                  DESCONTO," + Chr(13)
        SQL = SQL + "                  CANCELADOS)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + " AS REGISTRO," + Chr(13)
        SQL = SQL + " LPAD(NUMERO_CFE,9,'0') AS CUPOM , " + Chr(13)
        SQL = SQL + " CASE" + Chr(13)
        SQL = SQL + "   WHEN SITUACAO_CUPOM = 'P' THEN '00'" + Chr(13)
        SQL = SQL + "   WHEN SITUACAO_CUPOM = 'C' AND OPERACAO = '105' THEN '05'" + Chr(13)
        SQL = SQL + "   ELSE '02'" + Chr(13)
        SQL = SQL + " END," + Chr(13)
        SQL = SQL + " MAX(CNPJCPF)," + Chr(13)
        SQL = SQL + " NVL(SUM(TOTAL),0) AS TOTAL," + Chr(13)
        SQL = SQL + " NVL(SUM(ACRESCIMO),0) AS ACRESCIMO," + Chr(13)
        SQL = SQL + " NVL(SUM(DESCONTO),0) AS DESCONTO," + Chr(13)
        SQL = SQL + " NVL(SUM(CANCELAMENTO),0) AS CANCELADOS" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " NUMERO_CFE,SITUACAO_CUPOM,OPERACAO"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VendaEcfCupomItem (" + Chr(13)
        SQL = SQL + "                    Registro," + Chr(13)
        SQL = SQL + "                    Cupom," + Chr(13)
        SQL = SQL + "                    Sequencia," + Chr(13)
        SQL = SQL + "                    Produto," + Chr(13)
        SQL = SQL + "                    Quantidade," + Chr(13)
        SQL = SQL + "                    QuantCancel," + Chr(13)
        SQL = SQL + "                    Unidade," + Chr(13)
        SQL = SQL + "                    Total," + Chr(13)
        SQL = SQL + "                    BaseIcms," + Chr(13)
        SQL = SQL + "                    Reducao," + Chr(13)
        SQL = SQL + "                    Isento," + Chr(13)
        SQL = SQL + "                    Outras," + Chr(13)
        SQL = SQL + "                    Acrescimo," + Chr(13)
        SQL = SQL + "                    Desconto," + Chr(13)
        SQL = SQL + "                    Cancelados," + Chr(13)
        SQL = SQL + "                    Aliquota," + Chr(13)
        SQL = SQL + "                    ValorIcms," + Chr(13)
        SQL = SQL + "                    Cst," + Chr(13)
        SQL = SQL + "                    Cfop," + Chr(13)
        SQL = SQL + "                    CstPis," + Chr(13)
        SQL = SQL + "                    CstCofins," + Chr(13)
        SQL = SQL + "                    PisBase," + Chr(13)
        SQL = SQL + "                    Pis," + Chr(13)
        SQL = SQL + "                    CofinsBase," + Chr(13)
        SQL = SQL + "                    Cofins," + Chr(13)
        SQL = SQL + "                    AliquotaPis," + Chr(13)
        SQL = SQL + "                    AliquotaCofins," + Chr(13)
        SQL = SQL + "                    Serie," + Chr(13)
        SQL = SQL + "                    Chave_Acesso," + Chr(13)
        SQL = SQL + "                    Tanque," + Chr(13)
        SQL = SQL + "                    Bico," + Chr(13)
        SQL = SQL + "                    Aliquota_Fcp," + Chr(13)
        SQL = SQL + "                    Valor_Fcp," + Chr(13)
       'DESONERAÇÃO
        SQL = SQL + "                    IcmsDeson ," + Chr(13)
        SQL = SQL + "                    MotivoIcmsDeson ," + Chr(13)
        SQL = SQL + "                    CodBeneficio" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + " AS Registro," + Chr(13)                             'Registro
        SQL = SQL + " LPAD(V.Numero_Cfe,9,'0') AS Cupom," + Chr(13)                                 'Cupom
        SQL = SQL + " TRIM(TO_CHAR(V.Sequencia,'0000'))," + Chr(13)                                 'Sequencia
        SQL = SQL + " DECODE(V.Codigo,9999999,'00000-0',P.Codigo) AS Produto," + Chr(13)            'Produto
        SQL = SQL + " V.Quantidade," + Chr(13)                                                      'Quantidade
        SQL = SQL + " V.QtdE_Cancelado" + "," + Chr(13)                                             'QuantCancel
        SQL = SQL + " V.Embalagem," + Chr(13)                                                       'Unidade
        SQL = SQL + " V.Total," + Chr(13)                                                           'Total
        SQL = SQL + " V.BaseIcms," + Chr(13)                                                        'BaseIcms
        SQL = SQL + " V.Reducao," + Chr(13)                                                         'Reducao
        SQL = SQL + " V.Isento," + Chr(13)                                                          'Isento
        SQL = SQL + " V.Outras," + Chr(13)                                                          'Outras
        SQL = SQL + " V.Acrescimo," + Chr(13)                                                       'Acrescimo
        SQL = SQL + " V.Desconto," + Chr(13)                                                        'Desconto
        SQL = SQL + " V.Cancelamento," + Chr(13)                                                    'Cancelados
        SQL = SQL + " V.Icms," + Chr(13)                                                            'Aliquota
        SQL = SQL + " V.ValorIcms," + Chr(13)                                                       'ValorIcms
        SQL = SQL + " V.CstIcms," + Chr(13)                                                         'Cst
        SQL = SQL + " V.Cfop," + Chr(13)                                                            'Cfop
        SQL = SQL + " V.CstPis," + Chr(13)                                                          'CstPis
        SQL = SQL + " V.CstCofins," + Chr(13)                                                       'CstCofins
        SQL = SQL + " V.PisBase," + Chr(13)                                                         'PisBase
        SQL = SQL + " V.Pis," + Chr(13)                                                             'Pis
        SQL = SQL + " V.CofinsBase," + Chr(13)                                                      'CofinsBase
        SQL = SQL + " V.Cofins," + Chr(13)                                                          'Cofins
        SQL = SQL + " V.AliqPis," + Chr(13)                                                         'AliquotaPis
        SQL = SQL + " V.AliqCofins," + Chr(13)                                                      'AliquotaCofins
        SQL = SQL + " SUBSTR(LPAD(REPLACE(V.Numero_Serie,'-',''),20,'0'),12,9)," + Chr(13)          'Serie
        SQL = SQL + " V.Chave_Acesso," + Chr(13)                                                    'Chave_Acesso
        SQL = SQL + " DECODE(V.Tanque,NULL,NULL,LPAD(V.Tanque,2,'0'))," + Chr(13)                   'Tanque
        SQL = SQL + " DECODE(V.Bico,NULL,NULL,LPAD(V.Bico,2,'0'))," + Chr(13)                       'Bico
        SQL = SQL + " V.Aliquota_Fcp," + Chr(13)                                                    'Aliquota_Fcp
        SQL = SQL + " V.Valor_Fcp," + Chr(13)                                                       'Valor_Fcp
       'DESONERAÇÃO
        SQL = SQL + " V.IcmsDeson," + Chr(13)                                                       'IcmsDeson
        SQL = SQL + " V.MotivoIcmsDeson," + Chr(13)                                                 'MotivoIcmsDeson
        SQL = SQL + " V.CodBeneficio" + Chr(13)                                                     'CodBeneficio
        SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".Vi_Sl_VendasEcf_Produtos" + Link + "  V,CadProduto P " + Chr(13)
        SQL = SQL + " WHERE  ChaveRegistro=" + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND    V.Codigo=TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND   INSTR(P.Referencia,'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND    V.Situacao<>'C'" + Chr(13)
        SQL = SQL + " AND    V.Data>SYSDATE-365" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VendaEcfCupomNfce " + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + " AS Registro," + Chr(13)
        SQL = SQL + " LPAD(V.Numero_Cfe,9,'0') AS Cupom," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(V.Sequencia,'0000'))," + Chr(13)
        SQL = SQL + " V.Operacao," + Chr(13)
        SQL = SQL + " V.Chave_Acesso," + Chr(13)
        SQL = SQL + " SUBSTR(LPAD(REPLACE(V.Numero_Serie_Hardware,'-',''),20,'0'),12,9)" + Chr(13)
        SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".Nfce" + Link + " V" + Chr(13)
        SQL = SQL + " WHERE  V.Operacao NOT IN ('112') " + Chr(13)
        SQL = SQL + " AND    V.Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
        SQL = SQL + " AND    (V.Loja,V.Data,V.Pdv) IN (" + Chr(13)
        SQL = SQL + "                                   (SELECT CASE" + Chr(13)
        SQL = SQL + "                                                WHEN V.Loja<>Vi.Loja THEN" + Chr(13)
        SQL = SQL + "                                                                         (SELECT L1.Codigo" + Chr(13)
        SQL = SQL + "                                                                          FROM   " + CaminhoSistemaTerceiros + ".Loja" + Link + " L1" + Chr(13)
        SQL = SQL + "                                                                          WHERE  L1.LojaNota=L.Codigo" + Chr(13)
        SQL = SQL + "                                                                          AND    L1.LojaNota<>L1.Codigo" + Chr(13)
        SQL = SQL + "                                                                          AND    L1.Codigo=V.Loja" + Chr(13)
        SQL = SQL + "                                                                         )" + Chr(13)
        SQL = SQL + "                                                ELSE" + Chr(13)
        SQL = SQL + "                                                     L.Codigo" + Chr(13)
        SQL = SQL + "                                           END AS Loja," + Chr(13)
        SQL = SQL + "                                           Vi.Data," + Chr(13)
        SQL = SQL + "                                           Vi.Ecf" + Chr(13)
        SQL = SQL + "                                    FROM   " + CaminhoSistemaTerceiros + ".Vi_Sl_VendasEcf" + Link + " Vi," + Chr(13)
        SQL = SQL + "                                           " + CaminhoSistemaTerceiros + ".Loja" + Link + " L " + Chr(13)
        SQL = SQL + "                                    WHERE  Vi.Empresa=L.NumeroLoja" + Chr(13)
        SQL = SQL + "                                    AND    Vi.Empresa = " + CStr(EmpresaOrigem) + Chr(13)
        SQL = SQL + "                                    AND    Vi.ChaveRegistro=" + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + "                                 )" + Chr(13)
        SQL = SQL + " AND    (V.Loja,V.Data,V.Pdv,V.Numero_Cfe,V.Numero_Nfc,TRIM(TO_CHAR(V.Operacao,'000'))) IN (" + Chr(13)
        SQL = SQL + "                                                                                            SELECT X.Loja," + Chr(13)
        SQL = SQL + "                                                                                                   X.Data," + Chr(13)
        SQL = SQL + "                                                                                                   X.Pdv," + Chr(13)
        SQL = SQL + "                                                                                                   X.Numero_Cfe AS Cupom," + Chr(13)
        SQL = SQL + "                                                                                                   X.Numero_Nfc," + Chr(13)
        SQL = SQL + "                                                                                                   Max(TRIM(TO_CHAR(X.Operacao,'000')))" + Chr(13)
        SQL = SQL + "                                                                                                   FROM " + CaminhoSistemaTerceiros + ".Nfce" + Link + " X" + Chr(13)
        SQL = SQL + "                                                                                                   WHERE X.Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
        SQL = SQL + "                                                                                                   AND   V.Numero_Nfc=X.Numero_Nfc" + Chr(13)
        SQL = SQL + "                                                                                                   AND   X.Operacao NOT IN ('112') " + Chr(13)
        SQL = SQL + "                                                                                                   GROUP BY X.Loja," + Chr(13)
        SQL = SQL + "                                                                                                            X.Data," + Chr(13)
        SQL = SQL + "                                                                                                            X.Pdv," + Chr(13)
        SQL = SQL + "                                                                                                            X.Numero_Cfe," + Chr(13)
        SQL = SQL + "                                                                                                            X.Numero_Nfc" + Chr(13)
        SQL = SQL + "                                                                                           )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '******************************************************************************************************************************
        '*********************************** SUBINDO VALORES DOS ITENS CANCELADOS *****************************************************
        '******************************************************************************************************************************
        SQL = "SELECT V.ChaveRegistro," + Chr(13)
        SQL = SQL + " LPAD(V.Numero_Cfe,9,'0') AS Cupom," + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)
        SQL = SQL + " V.QtdE_Cancelado," + Chr(13)
        SQL = SQL + " V.Cancelamento," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(V.Sequencia,'0000')) AS Sequencia," + Chr(13)
        SQL = SQL + " V.Embalagem," + Chr(13)
        SQL = SQL + " V.Desconto," + Chr(13)
        SQL = SQL + " V.Icms," + Chr(13)
        SQL = SQL + " V.CstIcms," + Chr(13)
        SQL = SQL + " V.Cfop," + Chr(13)
        SQL = SQL + " SUBSTR(LPAD(REPLACE(V.Numero_Serie,'-',''),20,'0'),12,9) AS Serie," + Chr(13)          'Serie
        SQL = SQL + " V.Chave_Acesso " + Chr(13)                                                    'Chave_Acesso
        SQL = SQL + " FROM   " + CaminhoSistemaTerceiros + ".Vi_Sl_VendasEcf_Produtos" + Link + "  V,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE  V.ChaveRegistro=" + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND    V.Codigo=TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND   INSTR(P.Referencia,'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND    V.QtdE_Cancelado>" + MSqlNum("0") + Chr(13)
        SQL = SQL + " AND    V.Cancelamento>" + MSqlNum("0") + Chr(13)
        SQL = SQL + " AND    V.Total=" + MSqlNum("0") + Chr(13)
        SQL = SQL + " AND    V.Situacao='C'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = " SELECT COUNT(*) FROM VendaEcfCupomItem" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                SQL = SQL + " AND Produto = " + MSqlStr(TblCons("Codigo")) + Chr(13)
                SQL = SQL + " AND Cupom = " + MSqlStr(TblCons("Cupom")) + Chr(13)
                SQL = SQL + " AND Total > " + MSqlNum("0") + Chr(13)
                Set TblCons1 = AbreTabela.SqlSELECT(SQL)
                If TblCons1(0) <> 0 Then
                    SQL = "UPDATE VendaEcfCupomItem " + Chr(13)
                    SQL = SQL + " SET QuantCancel = " + MSqlNum(TblCons("Qtde_Cancelado")) + "," + Chr(13)
                    SQL = SQL + " Cancelados = " + MSqlNum(TblCons("Cancelamento")) + "," + Chr(13)
                    SQL = SQL + " Serie = " + MSqlStr(TblCons("Serie")) + "," + Chr(13)
                    SQL = SQL + " Chave_Acesso = " + MSqlStr(TblCons("Chave_Acesso")) + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                    SQL = SQL + " AND Cupom = " + MSqlStr(TblCons("Cupom")) + Chr(13)
                    SQL = SQL + " AND Produto = " + MSqlStr(TblCons("Codigo")) + Chr(13)
                    If UsuarioBanco = "ORACLE" Then
                        SQL = SQL + " AND ROWNUM = " + MSqlNum("1") + Chr(13)
                    End If
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " INSERT INTO VendaEcfCupomItem" + Chr(13)
                    SQL = SQL + " (" + Chr(13)
                    SQL = SQL + " Registro," + Chr(13)
                    SQL = SQL + " Cupom," + Chr(13)
                    SQL = SQL + " Sequencia," + Chr(13)
                    SQL = SQL + " Produto," + Chr(13)
                    SQL = SQL + " Quantidade," + Chr(13)
                    SQL = SQL + " QuantCancel," + Chr(13)
                    SQL = SQL + " Unidade," + Chr(13)
                    SQL = SQL + " Total," + Chr(13)
                    SQL = SQL + " Acrescimo," + Chr(13)
                    SQL = SQL + " Desconto," + Chr(13)
                    SQL = SQL + " Cancelados," + Chr(13)
                    SQL = SQL + " Aliquota," + Chr(13)
                    SQL = SQL + " Cst," + Chr(13)
                    SQL = SQL + " ValorIcms," + Chr(13)
                    SQL = SQL + " Cfop," + Chr(13)
                    SQL = SQL + " PisBase," + Chr(13)
                    SQL = SQL + " Pis," + Chr(13)
                    SQL = SQL + " CofinsBase," + Chr(13)
                    SQL = SQL + " Cofins," + Chr(13)
                    SQL = SQL + " AliquotaPis," + Chr(13)
                    SQL = SQL + " AliquotaCofins," + Chr(13)
                    SQL = SQL + " Serie," + Chr(13)
                    SQL = SQL + " Chave_Acesso " + Chr(13)
                    SQL = SQL + " )" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                          'Registro
                    SQL = SQL + " " + MSqlStr(TblCons("Cupom")) + "," + Chr(13)                  'Cupom
                    SQL = SQL + " " + MSqlStr(TblCons("Sequencia")) + "," + Chr(13)              'Sequencia
                    SQL = SQL + " " + MSqlStr(TblCons("Codigo")) + "," + Chr(13)                 'Produto
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'Quantidade
                    SQL = SQL + " " + MSqlNum(TblCons("Qtde_Cancelado")) + "," + Chr(13)         'QuantCancel
                    SQL = SQL + " " + MSqlStr(MNull(TblCons("Embalagem"))) + "," + Chr(13)       'Unidade
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'Total
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'Acrescimo
                    SQL = SQL + " " + MSqlNum(TblCons("Desconto")) + "," + Chr(13)               'Desconto
                    SQL = SQL + " " + MSqlNum(TblCons("Cancelamento")) + "," + Chr(13)           'Cancelados
                    SQL = SQL + " " + MSqlNum(TblCons("Icms")) + "," + Chr(13)                   'Aliquota
                    SQL = SQL + " " + MSqlStr(TblCons("CstIcms")) + "," + Chr(13)                'Cst
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'ValorIcms
                    SQL = SQL + " " + MSqlNum(TblCons("Cfop")) + "," + Chr(13)                   'Cfop
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'PisBase
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'Pis
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'CofinsBase
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'Cofins
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'AliquotaPis
                    SQL = SQL + " " + MSqlNum("0") + "," + Chr(13)                               'AliquotaCofins
                    SQL = SQL + " " + MSqlStr(TblCons("Serie")) + "," + Chr(13)                  'Serie
                    SQL = SQL + " " + MSqlStr(TblCons("Chave_Acesso")) + Chr(13)                 'Chave_Acesso
                    SQL = SQL + " )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '***************************************************************************************************************
                End If
                TblCons.MoveNext
            Wend
        End If
        '****************************************************************************************************************************
        '******************************************** INUTILIZADOS ******************************************************************
        '****************************************************************************************************************************
        SQL = "UPDATE VendaEcfCupom SET " + Chr(13)
        SQL = SQL + " Situacao = '05'" + Chr(13)
        SQL = SQL + " WHERE (Registro,Cupom) IN (SELECT N.Registro,N.Cupom" + Chr(13)
        SQL = SQL + "                            FROM   VendaEcfCupomNfce N,VendaEcf V" + Chr(13)
        SQL = SQL + "                            WHERE  N.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                            AND    V.Empresa  = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                            AND    V.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                            AND    N.Operacao = " + MSqlStr("105") + Chr(13)
        SQL = SQL + "                           )" + Chr(13)
        SQL = SQL + " AND Situacao <> '05'"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '******************************************** EMPRESA SIMPLES NACIONAL ******************************************************
        '****************************************************************************************************************************
        ' FEITO NO LINNER POIS NO SUPERUS NÃO TINHA CONDIÇÕES DE FAZER - DARLAN 13/04/2017
        '****************************************************************************************************************************
        If RegApur = 0 And SimplesCst090 <> "" Then
            SQL = " DELETE VendaEcfItemTmp"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " INSERT INTO   " + Chr(13)
            SQL = SQL + " VendaEcfItemTmp (" + Chr(13)
            SQL = SQL + "                  Registro," + Chr(13)
            SQL = SQL + "                  Sequencia," + Chr(13)
            SQL = SQL + "                  Produto," + Chr(13)
            SQL = SQL + "                  Quantidade," + Chr(13)
            SQL = SQL + "                  Unitario," + Chr(13)
            SQL = SQL + "                  Icms," + Chr(13)
            SQL = SQL + "                  Desconto," + Chr(13)
            SQL = SQL + "                  BaseIcms," + Chr(13)
            SQL = SQL + "                  Reducao," + Chr(13)
            SQL = SQL + "                  Custo," + Chr(13)
            SQL = SQL + "                  Nome," + Chr(13)
            SQL = SQL + "                  Unidade," + Chr(13)
            SQL = SQL + "                  Total," + Chr(13)
            SQL = SQL + "                  PisBase," + Chr(13)
            SQL = SQL + "                  Pis," + Chr(13)
            SQL = SQL + "                  CofinsBase," + Chr(13)
            SQL = SQL + "                  Cofins" + Chr(13)
            SQL = SQL + "               )" + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + "        " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + "        " + MSqlStr("01") + "," + Chr(13)
            SQL = SQL + "        " + MSqlStr("30000-4") + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(1) + "," + Chr(13)
            SQL = SQL + "            SUM(Total)" + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "        " + MSqlStr("NÃO TRIB") + "," + Chr(13)
            SQL = SQL + "        " + MSqlStr("UN") + "," + Chr(13)
            SQL = SQL + "            SUM(Total)" + "," + Chr(13)
            SQL = SQL + "            SUM(PisBase)" + "," + Chr(13)
            SQL = SQL + "            SUM(Pis)" + "," + Chr(13)
            SQL = SQL + "            SUM(CofinsBase)" + "," + Chr(13)
            SQL = SQL + "            SUM(Cofins)" + " " + Chr(13)
            SQL = SQL + " FROM   VendaEcfItem" + Chr(13)
            SQL = SQL + " WHERE  Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " DELETE VendaEcfItem" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " INSERT INTO VendaEcfItem" + Chr(13)
            SQL = SQL + " SELECT * FROM VendaEcfItemTmp"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaEcf SET" + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " Icms = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaEcfFiscais SET" + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " IcmsOutras = IcmsBase," + Chr(13)
            SQL = SQL + " Aliquota = 0," + Chr(13)
            SQL = SQL + " IcmsBase = 0," + Chr(13)
            SQL = SQL + " IcmsImposto = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Aliquota <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = " UPDATE VendaEcfCupomItem SET" + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " Aliquota = 0," + Chr(13)
            SQL = SQL + " ValorIcms = 0" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   Aliquota <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
        End If
        
1000
        TblConsVendaEcf.MoveNext
    Wend
    Set TblConsVendaEcf = Nothing
    '****************************************************************************************************************************
    If VerEstProc > 0 Then
        MsgBox "Existem notas que já foram processadas no estoque fiscal." + Chr(13) + "Ao importar o Movimento, AS notas serão excluidas do Estoque Fiscal," + Chr(13) + "sendo necessário o reprocesso após a importação que pode ser feita no caminho:" + Chr(13) + "Estoque Fiscal -> Movimentações", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub SubVerEstProc()
    '****************************************************************************************************************************
    Sistema = "Ecfs"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND EstoqueFiscalOK = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND TipoGems IN ('7','8')" + Chr(13)
    SQL = SQL + " AND DocumentoEspecie = 'MR'" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerEstProc = TblCons(0)
    Set TblCons = Nothing
End Sub
Private Sub Mips()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    Dim VerEstProc As Integer
    '****************************************************************************************************************************
    Sistema = "Mips"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + " AND EstoqueFiscalOK = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND TipoGems IN ('3','4') " + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VerEstProc = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or ListaChave.ListCount <> 0 Then
        SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('3','4')" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('3','4')" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************

        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('3','4')" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        SQL = SQL + " AND   TipoGems IN ('3','4')" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************

        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    'SEQUENCE - ESTGEMS
    '****************************************************************************************************************************
    Sequence = UCase("" + UsuarioOracle + ".Seq_EstGems" + EmpresaBase)
    '****************************************************************************************************************************
    If SequenceExiste(Sequence) = False Then
        '************************************************************************************************************************
        SQL = "SELECT MAX(Registro) FROM EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Inicio = MVal(Mid(TblCons(0), 3)) + 1
        Fim = 999999
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT BY 1 START WITH " + CStr(Val(Inicio)) + " CACHE 1000 MAXVALUE " + CStr(Val(Fim)) + " MINVALUE " + CStr(Inicio) + " CYCLE ORDER"
            CriaObjeto (SQL)
        End If
        '************************************************************************************************************************
        If UsuarioBanco = "PG" Then
            SQL = "CREATE SEQUENCE " + Sequence + " INCREMENT 1 MINVALUE " + CStr(Inicio) + " MAXVALUE " + CStr(Val(Fim)) + " START " + CStr(Val(Inicio)) + " CYCLE"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = " SELECT ChaveRegistro,Data,Sum(Total)as Total,Loja,Entrada_Saida,Documento,TipoMovimentacao,Observacao FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
    SQL = SQL + " WHERE Loja = " + CStr(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Total > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   (Entrada_Saida,ChaveRegistro)" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT SUBSTR(RegFiscal,1,1) AS TipoNota,TO_NUMBER(SUBSTR(RegFiscal,3)) AS ChaveRegistro FROM EstGems " + Chr(13)
    SQL = SQL + "                                      WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                                      AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                      AND   RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
   '****************************************************************************************************************************
    If ListaChave.ListCount <> 0 Then
       SQL = SQL + " AND (" + Chr(13)
       For A = 0 To ListaChave.ListCount - 1
           If A = 0 Then
              SQL = SQL + "      RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           Else
              SQL = SQL + "      OR RegFiscal LIKE '%" + ListaChave.List(A) + "%'" + Chr(13)
           End If
       Next A
       SQL = SQL + "     )" + Chr(13)
    End If
    '****************************************************************************************************************************
    SQL = SQL + " GROUP BY ChaveRegistro,Data,Loja,Entrada_Saida,Documento,TipoMovimentacao,Observacao"
    SQL = SQL + " ORDER BY Data,ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
        Termometro.Visible = True
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsEstgems.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
100
        '********************************************************************************************************************
        If UsuarioBanco = "ORACLE" Then
            SQL = " SELECT " + Sequence + ".NEXTVAL AS Reg FROM DUAL"
        End If
        If UsuarioBanco = "PG" Then
            SQL = " SELECT NEXTVAL(" + MSqlStr(Sequence) + ") AS Reg"
        End If
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        Registro = EmpresaBase + PFormat(TblEstGems("Reg"), "##############")
        Set TblEstGems = Nothing
        '********************************************************************************************************************
        SQL = "SELECT Registro FROM EstGems"
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        Set TblConsViEntradasTeste = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsViEntradasTeste.EOF) Then
            Set TblConsViEntradasTeste = Nothing
            GoTo 100
        End If
        Set TblConsViEntradasTeste = Nothing
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        Data = TblConsEstgems("Data")
        Prazo = "0"
        Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Loja")), "####"), "Emp"), "##")
        '************************************************************************************************************************
        CfopTrOk = False
        CfopTr = "000"
        If TblConsEstgems("Entrada_Saida") = "S" Then CfopTrOk = False
        If TblConsEstgems("Entrada_Saida") = "E" Then CfopTrOk = True
        '************************************************************************************************************************
        If CfopTrOk = False Then
            TipoGems = "4"
            EmpresaEntrada = ""
            EmpresaSaida = PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Loja")), "####"), "Emp"), "##")
            '********************************************************************************************************************
        Else
            TipoGems = "3"
            EmpresaEntrada = PFormat(VinculoEmpresa(PFormat(CStr(TblConsEstgems("Loja")), "####"), "Emp"), "##")
            EmpresaSaida = ""
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        Locais = "00000"
        Pedido = ""
        ConferidoOk = "X"
        UsuarioCadastro = UsuarioOracle
        EtiquetaOk = "X"
        EstoqueOk = "X"
        EstoqueFiscalOk = ""
        PagarOk = "X"
        ReceberOk = "X"
        '************************************************************************************************************************
        '********************************************* CONTABIL 2 ***************************************************************
        '************************************************************************************************************************
        Documento = PFormat(TblConsEstgems("Documento"), "######")
        DocumentoSerie = "00"
        DocumentoEspecie = "RQ"
        DocumentoData = TblConsEstgems("Data")
        DocumentoEmitente = PFormat(TblConsEstgems("Loja"), "{#####-#}")
        '****************************************************************************************************************************
        SQL = " SELECT CnpjCpf FROM CadFornecedor" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(DocumentoEmitente)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            DocumentoCnpjCpf = TblCons("CnpjCpf")
        Else
            DocumentoCnpjCpf = 0
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        TipoMovimento = PFormat(TblConsEstgems("TipoMovimentacao"), "###")
        TipoMovimentoPg = TipoMovimento
        CF = "0000000"
        Cfop = "0000"
        Ipi = 0
        Icms = 0
        IcmsDevido = 0
        '****************************************************************************************************************************
        SegFrete = 0
        DespAces = 0
        DespDiversas = 0
        Desconto = 0
        DescontoProduto = 0
        PautaFiscal = 0
        AReceber = 0
        BaseIpi = 0
        BaseIcms = 0
        ValorContabil = 0
        ValorTotal = MVal(TblConsEstgems("Total"))
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + TblConsEstgems("Entrada_Saida") + PFormat(TblConsEstgems("ChaveRegistro"), "#########") + " " + Trim(TblConsEstgems("Observacao"))
        ContabilCalcular = ""
        '****************************************************************************************************************************
        '********************************************* PRODUTO **********************************************************************
        '****************************************************************************************************************************
        FreteItem = ""
        FreteNota = ""
        AliquotaFrete = 0
        DespAcesItem = ""
        DespAcesAliquota = 0
        DescontoItem = ""
        '****************************************************************************************************************************
        '********************************************* APLICACAO ********************************************************************
        '****************************************************************************************************************************
        Aplicacao = ""
        CCustoRat = "00000"
        '****************************************************************************************************************************
        '********************************************* PAGAR ************************************************************************
        '****************************************************************************************************************************
        PagarCalcular = ""
        '****************************************************************************************************************************
        '********************************************* FISCAIS **********************************************************************
        '****************************************************************************************************************************
        FiscaisCalcular = ""
        GnreValor = 0
        GnreData = "01/01/2000"
        GareValor = 0
        GareNaoCalc = ""
        '****************************************************************************************************************************
        RegFiscal = TblConsEstgems("Entrada_Saida") + PFormat(TblConsEstgems("ChaveRegistro"), "#########")
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "################"
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A1024"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = Locais: CpoMas(NCpo) = "#####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "A329"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "EtiquetaOk": CpoTxt(NCpo) = EtiquetaOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueFiscalOk": CpoTxt(NCpo) = EstoqueFiscalOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarOk": CpoTxt(NCpo) = PagarOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = ReceberOk: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* CONTABIL 2 *******************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Documento: CpoMas(NCpo) = "######": DocPos = NCpo
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoCnpjCpf": CpoTxt(NCpo) = DocumentoCnpjCpf: CpoMas(NCpo) = "A18"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimentoPg": CpoTxt(NCpo) = TipoMovimentoPg: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = CF: CpoMas(NCpo) = "#######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Round(Icms, 2): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevido": CpoTxt(NCpo) = Round(IcmsDevido, 2): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = DespAces: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespDiversas": CpoTxt(NCpo) = DespDiversas: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoProduto": CpoTxt(NCpo) = DescontoProduto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "PautaFiscal": CpoTxt(NCpo) = PautaFiscal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "AReceber": CpoTxt(NCpo) = AReceber: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = ContabilCalcular: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* PRODUTO **********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteNota": CpoTxt(NCpo) = FreteNota: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesItem": CpoTxt(NCpo) = DespAcesItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesAliquota": CpoTxt(NCpo) = DespAcesAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* APLICACAO ********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        NCpo = NCpo + 1: Cpo(NCpo) = "CCustoRat": CpoTxt(NCpo) = CCustoRat: CpoMas(NCpo) = "#####"
        '****************************************************************************************************************************
        '********************************************* PAGAR ************************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarCalcular": CpoTxt(NCpo) = PagarCalcular: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* FISCAIS **********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = FiscaisCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreValor": CpoTxt(NCpo) = GnreValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreData": CpoTxt(NCpo) = GnreData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareValor": CpoTxt(NCpo) = GareValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareNaoCalc": CpoTxt(NCpo) = GareNaoCalc: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "A10"
        '****************************************************************************************************************************
        SQL = "INSERT INTO EstGems(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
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
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " ESTGEMSFISCAIS (" + Chr(13)
        SQL = SQL + "                 REGISTRO," + Chr(13)
        SQL = SQL + "                 ALIQUOTA," + Chr(13)
        SQL = SQL + "                 ICMSBASE," + Chr(13)
        SQL = SQL + "                 ICMSST," + Chr(13)
        SQL = SQL + "                 ICMSIsento," + Chr(13)
        SQL = SQL + "                 ICMSOutras," + Chr(13)
        SQL = SQL + "                 IPIBASE," + Chr(13)
        SQL = SQL + "                 IPIIsento," + Chr(13)
        SQL = SQL + "                 IPIOutras," + Chr(13)
        SQL = SQL + "                 IPICREDITO," + Chr(13)
        SQL = SQL + "                 TipoMovimento," + Chr(13)
        SQL = SQL + "                 IPIImposto," + Chr(13)
        SQL = SQL + "                 ICMSImposto," + Chr(13)
        SQL = SQL + "                 PISBASE," + Chr(13)
        SQL = SQL + "                 PIS," + Chr(13)
        SQL = SQL + "                 COFINSBASE," + Chr(13)
        SQL = SQL + "                 COFINS" + Chr(13)
        SQL = SQL + "                )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " " + MSqlStr(TipoMovimento) + "," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   Entrada_Saida =  " + MSqlStr(TblConsEstgems("Entrada_Saida")) + Chr(13)
        If UsuarioBanco = "ORACLE" Then
            SQL = SQL + " GROUP BY " + MSqlStr(Registro) + "," + MSqlStr(TipoMovimento)
        End If
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        PerSegFrete = 0
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " ESTGEMSITEM (" + Chr(13)
        SQL = SQL + "               REGISTRO," + Chr(13)
        SQL = SQL + "               PRODUTO," + Chr(13)
        SQL = SQL + "               QUANTIDADE," + Chr(13)
        SQL = SQL + "               UNITARIO," + Chr(13)
        SQL = SQL + "               IPI," + Chr(13)
        SQL = SQL + "               ICMS," + Chr(13)
        SQL = SQL + "               SegFrete," + Chr(13)
        SQL = SQL + "               DESCONTO," + Chr(13)
        SQL = SQL + "               BASEIPI," + Chr(13)
        SQL = SQL + "               BASEICMS," + Chr(13)
        SQL = SQL + "               REDUCAO," + Chr(13)
        SQL = SQL + "               CUSTO," + Chr(13)
        SQL = SQL + "               ETIQUETA," + Chr(13)
        SQL = SQL + "               ESTOQUE," + Chr(13)
        SQL = SQL + "               DESPACES," + Chr(13)
        SQL = SQL + "               EMBALAGEM," + Chr(13)
        SQL = SQL + "               SEQUENCIA," + Chr(13)
        SQL = SQL + "               TOTAL," + Chr(13)
        SQL = SQL + "               DESCONTORAT," + Chr(13)
        SQL = SQL + "               DESCONTOPER," + Chr(13)
        SQL = SQL + "               PISBASE," + Chr(13)
        SQL = SQL + "               PIS," + Chr(13)
        SQL = SQL + "               COFINSBASE," + Chr(13)
        SQL = SQL + "               COFINS," + Chr(13)
        SQL = SQL + "               DECRETO," + Chr(13)
        SQL = SQL + "               BASEICMSST," + Chr(13)
        SQL = SQL + "               VALORICMSST" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)                                  'PRODUTO
        SQL = SQL + " SUM(V.QUANTIDADE)," + Chr(13)                         'QUANTIDADE
        SQL = SQL + " SUM(V.TOTAL)/SUM(V.QUANTIDADE)," + Chr(13)            'UNITARIO
        SQL = SQL + " 0.00," + Chr(13)                                      'IPI
        SQL = SQL + " 0.00," + Chr(13)                                      'ICMS
        SQL = SQL + " SUM(V.TOTAL) *" + MSqlNum(PerSegFrete) + "," + Chr(13) 'SegFrete
        SQL = SQL + " 0," + Chr(13)                                         'DESCONTO
        SQL = SQL + " 0.00," + Chr(13)                                      'BASEIPI
        SQL = SQL + " 0.00," + Chr(13)                                      'BASEICMS
        SQL = SQL + " 0.00," + Chr(13)                                      'REDUCAO
        SQL = SQL + " 0.00," + Chr(13)                                      'CUSTO
        SQL = SQL + " NULL," + Chr(13)                                      'ETIQUETA
        SQL = SQL + " NULL," + Chr(13)                                      'ESTOQUE
        SQL = SQL + " 0.00," + Chr(13)                                      'DESPACES
        SQL = SQL + " 1," + Chr(13)                                         'EMBALAGEM
        SQL = SQL + " '0000'," + Chr(13)                                    'SEQUENCIA
        SQL = SQL + " SUM(V.TOTAL)," + Chr(13)                              'TOTAL
        SQL = SQL + " NULL," + Chr(13)                                      'DESCONTORAT
        SQL = SQL + " 0.00," + Chr(13)                                      'DESCONTOPER
        SQL = SQL + " 0.00," + Chr(13)                                      'PISBASE
        SQL = SQL + " 0.00," + Chr(13)                                      'PIS
        SQL = SQL + " 0.00," + Chr(13)                                      'COFINSBASE
        SQL = SQL + " 0.00," + Chr(13)                                      'COFINS
        SQL = SQL + " '0000'," + Chr(13)                                    'DECRETO
        SQL = SQL + " 0.00," + Chr(13)                                      'BASEICMSST
        SQL = SQL + " 0.00" + Chr(13)                                       'VALORICMSST
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + "  V,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   V.Produto = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND   INSTR(P.Referencia,'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND   V.Entrada_Saida =  " + MSqlStr(TblConsEstgems("Entrada_Saida"))
        SQL = SQL + " AND   V.QUANTIDADE <> 0" + Chr(13)
        SQL = SQL + " GROUP BY P.Codigo"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
1000
        TblConsEstgems.MoveNext
    Wend
    Set TblConsEstgems = Nothing
    '****************************************************************************************************************************
    If VerEstProc > 0 Then
        MsgBox "Existem notas que já foram processadas no estoque fiscal." + Chr(13) + "Ao importar o Movimento, AS notas serão excluidas do Estoque Fiscal," + Chr(13) + "sendo necessário o reprocesso após a importação que pode ser feita no caminho:" + Chr(13) + "Estoque Fiscal -> Movimentações", vbExclamation, "Atenção !!!"
        ImportacaoCancelada = True: Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Cartao()
    '****************************************************************************************************************************
    Sistema = "Cartão"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Then
        SQL = " DELETE CCCCartao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM CCCCartao " + Chr(13)
        SQL = SQL + "                    WHERE Loja = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM CCCCartao"
    Set TblConsCartao = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblConsCartao("Registro")) Then
        Registro = "000000"
    Else
        Registro = CStr(Val(TblConsCartao("Registro")))
    End If
    Set TblConsCartao = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Chave FROM " + CaminhoSistemaTerceiros + ".VI_SL_Cartao" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + CStr(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Valor > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   Chave" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT TO_NUMBER(Cartao) FROM CCCCartao " + Chr(13)
    SQL = SQL + "                                      WHERE Loja = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                                      AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
        Termometro.Visible = True
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_CARTAO" + Link + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Valor > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   Chave" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT TO_NUMBER(Cartao) FROM CCCCartao " + Chr(13)
    SQL = SQL + "                                      WHERE Loja = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                                      AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    SQL = SQL + " ORDER BY Emissao,Chave"
    '****************************************************************************************************************************
    Set TblConsCartao = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    While Not (TblConsCartao.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        '*********************************************  C A R T A O  ************************************************************
        '************************************************************************************************************************
        Registro = PFormat(Registro + 1, "#######")
        Operadora = TblConsCartao("Cod_Part")
        Chave = MVal(TblConsCartao("Chave"))
        Loja = PFormat(VinculoEmpresa(PFormat(CStr(TblConsCartao("Empresa")), "####"), "Emp"), "##")
        Emissao = TblConsCartao("Emissao")
        Vencimento = TblConsCartao("Vencimento")
        Recebimento = TblConsCartao("Pagamento")
        Valor = TblConsCartao("Valor")
        CHECKOUT = PFormat(TblConsCartao("Pdv"), "##")
        Entrada = TblWorkEmp("Data")
        '************************************************************************************************************************
        SQL = "INSERT INTO CccCartao (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Operadora," + Chr(13)
        SQL = SQL + "Cartao," + Chr(13)
        SQL = SQL + "Loja," + Chr(13)
        SQL = SQL + "Emissao," + Chr(13)
        SQL = SQL + "Vencimento," + Chr(13)
        SQL = SQL + "Recebimento," + Chr(13)
        SQL = SQL + "Valor," + Chr(13)
        SQL = SQL + "Observacao," + Chr(13)
        SQL = SQL + "CheckOut," + Chr(13)
        SQL = SQL + "Entrada," + Chr(13)
        SQL = SQL + "Liquido," + Chr(13)
        SQL = SQL + "TaxaS," + Chr(13)
        SQL = SQL + "TipoInclusao)"
        SQL = SQL + "VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlStr(Operadora) + "," + Chr(13)
        SQL = SQL + MSqlStr(CStr(Chave)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Loja) + "," + Chr(13)
        SQL = SQL + MSqlDat(Emissao) + "," + Chr(13)
        SQL = SQL + MSqlDat(Vencimento) + "," + Chr(13)
        SQL = SQL + MSqlDat(Recebimento) + "," + Chr(13)
        SQL = SQL + AspTip + MSqlNum(Valor) + AspTip + "," + Chr(13)
        SQL = SQL + MSqlStr("ImportaDO Sistema Superus") + "," + Chr(13)
        SQL = SQL + MSqlStr(CHECKOUT) + "," + Chr(13)
        SQL = SQL + MSqlDat(Entrada) + "," + Chr(13)
        SQL = SQL + AspTip + MSqlNum(Valor) + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + MSqlNum(0) + AspTip + ","
        SQL = SQL + MSqlStr("I") + Chr(13)
        SQL = SQL + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        TblConsCartao.MoveNext
    Wend
    Set TblConsCartao = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub Inventario()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Sistema = "Inventario Estoque"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Then
        SQL = " DELETE LivEstInvItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM LivEstInv " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE LivEstInv " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM LivEstInv"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBase)
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblLivEstInv("Registro")) Then
        Registro = EmpresaBase + "000000"
    Else
        Registro = CStr(Val(TblLivEstInv("Registro")))
    End If
    Set TblLivEstInv = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) AS TOTREG FROM (" + Chr(13)
    SQL = SQL + " SELECT chaveregistro FROM " + CaminhoSistemaTerceiros + ".VI_SL_INVENTARIO" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + CStr(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " GROUP BY ChaveRegistro" + Chr(13)
    SQL = SQL + " ) " + Chr(13)
    '****************************************************************************************************************************
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivEstInv.EOF) Then
       TotReg# = TblLivEstInv("TOTREG")
    Else
       TotReg# = 0
    End If
    Set TblLivEstInv = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Chaveregistro, Empresa, Data FROM " + CaminhoSistemaTerceiros + ".VI_SL_INVENTARIO" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + CStr(EmpresaOrigem) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   TRIM(TO_CHAR(NVL(ChaveRegistro,0),'0000000000'))" + Chr(13)
    SQL = SQL + "                      NOT IN (" + Chr(13)
    SQL = SQL + "                              SELECT RegFiscal FROM LIVESTINV " + Chr(13)
    SQL = SQL + "                              WHERE Empresa = " + MSqlStr(EmpresaBase) + Chr(13)
    SQL = SQL + "                              AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                              AND   RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                              )" + Chr(13)
    SQL = SQL + " GROUP BY Chaveregistro, Empresa, Data" + Chr(13)
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TotReg#
        Termometro.Visible = True
    Else
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Aw = 0
    While Not (TblLivEstInv.EOF)
        If Aw = TotReg# Then GoTo 1000
        RegFiscal = PFormat(TblLivEstInv("ChaveRegistro"), "##########")
        SQL = "SELECT Max(Registro) AS Registro FROM LivEstInv"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(VinculoEmpresa(CStr(TblLivEstInv("Empresa")), ""))
        SQL = SQL + " AND REGFISCAL = " + MSqlStr(RegFiscal) + Chr(13)
        Set TblLivEst = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblLivEst("Registro")) Then
            '************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents: Aw = Aw + 1
            '************************************************************************************************************************
            '********************************************* CADASTRO 1 ***************************************************************
            '************************************************************************************************************************
            Data = Format(TblLivEstInv("Data"), "DD/MM/YYYY")
            Empresa = PFormat(VinculoEmpresa(PFormat(CStr(TblLivEstInv("Empresa")), "####"), "Emp"), "##")
            Observacao = " INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + CStr(TblLivEstInv("ChaveRegistro"))
            GemsOk = ""
            '************************************************************************************************************************
            SQL = "INSERT INTO LivEstInv(" + Chr(13)
            SQL = SQL + "Registro," + Chr(13)
            SQL = SQL + "Data," + Chr(13)
            SQL = SQL + "Empresa," + Chr(13)
            SQL = SQL + "Observacao," + Chr(13)
            SQL = SQL + "RegFiscal," + Chr(13)
            SQL = SQL + "GemsOK)" + Chr(13)
            SQL = SQL + "Values (" + Chr(13)
            SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + MSqlDat(Data) + "," + Chr(13)
            SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)
            SQL = SQL + MSqlStr(Observacao) + "," + Chr(13)
            SQL = SQL + MSqlStr(RegFiscal) + "," + Chr(13)
            SQL = SQL + MSqlStr(GemsOk) + Chr(13)
            SQL = SQL + " )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " LIVESTINVITEM (" + Chr(13)
            SQL = SQL + "                  REGISTRO," + Chr(13)
            SQL = SQL + "                  PRODUTO," + Chr(13)
            SQL = SQL + "                  QUANTIDADE," + Chr(13)
            SQL = SQL + "                  UNITARIO," + Chr(13)
            SQL = SQL + "                  TOTAL" + Chr(13)
            SQL = SQL + "                 )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
            SQL = SQL + " NVL(SUM(V.QUANTIDADE),0)  AS QUANTIDADE," + Chr(13)
            SQL = SQL + "'',"
            SQL = SQL + " NVL(SUM(V.TOTAL),0)  AS TOTAL" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_INVENTARIO" + Link + "  V,CadProduto P" + Chr(13)
            SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
            SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
            SQL = SQL + " AND   INSTR(P.Referencia,'FISCAL') = 0" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + " P.Codigo"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = "UPDATE LIVESTINVITEM" + Chr(13)
            SQL = SQL + "SET UNITARIO = TOTAL / QUANTIDADE" + Chr(13)
            SQL = SQL + "WHERE REGISTRO = " + MSqlNum(Registro) + Chr(13)
            SQL = SQL + "AND QUANTIDADE <> 0"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
        End If
        TblLivEstInv.MoveNext
    Wend
1000
    Set TblLivEstInv = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Produtos()
    '*****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 200
    '*****************************************************************************************************************************
    Termometro.Visible = True
    '*****************************************************************************************************************************
    SQL = "UPDATE CadProduto SET" + Chr(13)
    SQL = SQL + "Referencia = 'FISCAL'||SUBSTR(Codigo,1,5)||SUBSTR(Codigo,7,1)" + Chr(13)
    SQL = SQL + "WHERE Referencia IS NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 6
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_SuperusProdutosTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 8
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ProdutosAtualizaTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 10
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_SuperusProdutosTmp AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " '       ' AS Codigo," + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " SUBSTR(Nome,1,38) AS Nome," + Chr(13)
    SQL = SQL + " Nome AS NomeComplementar," + Chr(13)
    SQL = SQL + " Unidade," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(CreditoPis,'9')) AS CreditoPis," + Chr(13)
    SQL = SQL + " CreditoPisPer," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(CreditoCofins,'9')) AS CreditoCofins," + Chr(13)
    SQL = SQL + " CreditoCofinsPer," + Chr(13)
    SQL = SQL + " NatRec," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " Departamento," + Chr(13)
    SQL = SQL + " Decreto," + Chr(13)
    SQL = SQL + " IncideFcp," + Chr(13)
    SQL = SQL + " Situacao," + Chr(13)
    SQL = SQL + " SituacaoFe," + Chr(13)
    If EmpresaUF = "RS" Then
       SQL = SQL + " Aliquota_c185 AS SintegraIcm," + Chr(13)
    Else
       SQL = SQL + " SintegraIcm," + Chr(13)
    End If
    SQL = SQL + " SintegraReducao," + Chr(13)
    SQL = SQL + " SintegraIpi," + Chr(13)
    SQL = SQL + " Ncm," + Chr(13)
    SQL = SQL + " LPAD(NVL(Ean,'0'),13,'0') AS Ean ," + Chr(13)
    SQL = SQL + " Dum14," + Chr(13)
    SQL = SQL + " Setor," + Chr(13)
    SQL = SQL + " Ex_Ipi," + Chr(13)
    SQL = SQL + " TipoItem," + Chr(13)
    SQL = SQL + " CodTipoProduto," + Chr(13)
    SQL = SQL + " TipoProduto," + Chr(13)
    SQL = SQL + " Cest," + Chr(13)
   'If UsuarioBanco = "PG" Then
   '    SQL = SQL + " COALESCE(CodigoAnp,0)::varchar AS CodigoAnp," + Chr(13)
   'Else
   '    SQL = SQL + " TO_CHAR(NVL(CodigoAnp,0)) AS CodigoAnp," + Chr(13)
   'End If
    SQL = SQL + " LPAD(CodigoAnp,9,'0') AS CodigoAnp," + Chr(13)
    SQL = SQL + " Excecao" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + CaminhoSistemaTerceiros + ".Vi_SL_Produtos" + Link + Chr(13)
    '*****************************************************************************************************************************
   'SQL = SQL + " WHERE referencia = '3643'" + Chr(13) - QUICK ACESS
    '*****************************************************************************************************************************
    SQL = SQL + " MINUS" + Chr(13)
    '*************************************************************************************************************************
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " '       ' AS Codigo," + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " SUBSTR(Nome,1,38) AS Nome," + Chr(13)
    SQL = SQL + " NomeComplementar," + Chr(13)
    SQL = SQL + " Unidade," + Chr(13)
    SQL = SQL + " CreditoPis," + Chr(13)
    SQL = SQL + " CreditoPisPer," + Chr(13)
    SQL = SQL + " CreditoCofins," + Chr(13)
    SQL = SQL + " CreditoCofinsPer," + Chr(13)
    SQL = SQL + " NatRec," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " Departamento," + Chr(13)
    SQL = SQL + " Decreto," + Chr(13)
    SQL = SQL + " NVL(IncideFcp,'X') AS IncideFcp," + Chr(13)
    SQL = SQL + " NVL(Situacao,'XXX') AS Situacao," + Chr(13)
    SQL = SQL + " SituacaoFe," + Chr(13)
    SQL = SQL + " SintegraIcm," + Chr(13)
    SQL = SQL + " SintegraReducao," + Chr(13)
    SQL = SQL + " SintegraIpi," + Chr(13)
    SQL = SQL + " Dip," + Chr(13)
    SQL = SQL + " Ean," + Chr(13)
    SQL = SQL + " Dum14," + Chr(13)
    SQL = SQL + " Setor," + Chr(13)
    SQL = SQL + " Exipi," + Chr(13)
    SQL = SQL + " NVL(Atividade,'XX') AS Atividade," + Chr(13)
    SQL = SQL + " CodTipoProduto," + Chr(13)
    SQL = SQL + " TipoProduto," + Chr(13)
    SQL = SQL + " Cest," + Chr(13)
    SQL = SQL + " CodigoAnp," + Chr(13)
    SQL = SQL + " Excecao" + Chr(13)
    SQL = SQL + " FROM   CadProduto" + Chr(13)
   'SQL = SQL + " Registros " + Chr(13)
   'SQL = SQL + " WHERE  EXISTS " + Chr(13)
   'SQL = SQL + "(SELECT 1 FROM   " + CaminhoSistemaTerceiros + ".Produtos_Ean" + Link + "  E " + Chr(13)
   'SQL = SQL + " WHERE  E.Codigo = TO_NUMBER(Registros.Referencia)  AND  E.VendaPadrao='S' AND  ROWNUM=1)" + Chr(13)
   'SQL = SQL + " AND INSTR(Registros.Referencia,'FISCAL') = 0"
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 50
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosTmp_Cod ON " + "T" + UsuarioCodigo + "_SuperusProdutosTmp(Codigo)COMPUTE STATISTICS NOLOGGING" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 55
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosTmp_Ref ON " + "T" + UsuarioCodigo + "_SuperusProdutosTmp(Referencia)COMPUTE STATISTICS NOLOGGING" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 60

    
    
    
    
    
    
    
    
    
    
    '*****************************************************************************************************************************
    '*********************************************** METODO ACUMULADO ************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "        SELECT Referencia FROM " + "T" + UsuarioCodigo + "_SuperusProdutosTmp" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    Set TblConsExist = AbreTabela.SqlSELECT(SQL)
    RegsExist = TblConsExist(0)
    Set TblConsExist = Nothing
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_RegsExist" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_RegsExist AS " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Codigo" + Chr(13)
    SQL = SQL + " FROM   (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       Codigo" + Chr(13)
    SQL = SQL + "       FROM   (" + Chr(13)
    SQL = SQL + "               SELECT" + Chr(13)
    SQL = SQL + "                 Codigo" + Chr(13)
    SQL = SQL + "                 FROM   (" + Chr(13)
    SQL = SQL + "                           SELECT SUBSTR(Registro,1,5)||'-'|| SUBSTR(Registro,6,1) AS Codigo" + Chr(13)
    SQL = SQL + "                           FROM   RegistroPadrao" + Chr(13)
    SQL = SQL + "                           MINUS" + Chr(13)
    SQL = SQL + "                           SELECT Codigo AS Codigo" + Chr(13)
    SQL = SQL + "                           FROM   CadProduto" + Chr(13)
    SQL = SQL + "                         ) A" + Chr(13)
    SQL = SQL + "               ) B" + Chr(13)
    SQL = SQL + "       MINUS" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       Codigo" + Chr(13)
    SQL = SQL + "       FROM" + Chr(13)
    SQL = SQL + "               (" + Chr(13)
    SQL = SQL + "                 SELECT REPLACE (Codigo,'-','') AS Codigo" + Chr(13)
    SQL = SQL + "                 FROM   CodigoPadrao" + Chr(13)
    SQL = SQL + "                 UNION" + Chr(13)
    SQL = SQL + "                 SELECT REPLACE (Codigo,'-','') AS Codigo" + Chr(13)
    SQL = SQL + "                 FROM   CadProduto" + Chr(13)
    SQL = SQL + "                 UNION" + Chr(13)
    SQL = SQL + "                 SELECT REPLACE (Codigo,'-','') AS Codigo" + Chr(13)
    SQL = SQL + "                 FROM T" + UsuarioCodigo + "_SuperusProdutosTmp" + Chr(13)
    SQL = SQL + "               ) C" + Chr(13)
    SQL = SQL + " ) D" + Chr(13)
    SQL = SQL + " WHERE ROWNUM <= " + MSqlNum(RegsExist) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX T" + UsuarioCodigo + "_RegsExist ON " + "T" + UsuarioCodigo + "_RegsExist(Codigo) COMPUTE STATISTICS NOLOGGING" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_SuperusProdutosTmp A SET " + Chr(13)
        SQL = SQL + "Codigo=NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_SuperusProdutosTmp A SET " + Chr(13)
        SQL = SQL + "A.Codigo=" + Chr(13)
        SQL = SQL + "(SELECT " + Chr(13)
        SQL = SQL + "           B.Codigo" + Chr(13)
        SQL = SQL + "           FROM   CadProduto B" + Chr(13)
        SQL = SQL + "           WHERE  A.Referencia=B.Referencia" + Chr(13)
        SQL = SQL + "          )" + Chr(13)
        SQL = SQL + " WHERE  EXISTS(SELECT 1 FROM   CadProduto B " + Chr(13)
        SQL = SQL + "               WHERE  A.Referencia=B.Referencia" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If UsuarioBanco = "PG" Then
        '****************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_SuperusProdutosTmp A SET " + Chr(13)
        SQL = SQL + "Codigo=NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_SuperusProdutosTmp A SET " + Chr(13)
        SQL = SQL + " Codigo = B.Codigo" + Chr(13)
        SQL = SQL + " FROM   CadProduto B" + Chr(13)
        SQL = SQL + " WHERE  A.Referencia=B.Referencia" + Chr(13)
        SQL = SQL + "        AND EXISTS (SELECT 1" + Chr(13)
        SQL = SQL + "                    FROM   CadProduto B" + Chr(13)
        SQL = SQL + "                    WHERE  A.Referencia=B.Referencia" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_SuperusProdutosTmp SET " + Chr(13)
    SQL = SQL + " Codigo = NULL" + Chr(13)
    SQL = SQL + " WHERE  ASCII(Codigo) = 32" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    
    Termometro.Value = 75
    '*****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_SuperusProdutosTmp SET " + Chr(13)
    SQL = SQL + " Codigo=SUBSTR(LPAD(Referencia,6,'0'),1,5)||'-'||SUBSTR(LPAD(Referencia,6,'0'),6,1)" + Chr(13)
    SQL = SQL + " WHERE  (Codigo IS NULL OR ASCII(Codigo) = 32)" + Chr(13)
    SQL = SQL + " AND    TO_NUMBER(Referencia) <=999999" + Chr(13)
    SQL = SQL + " AND    Referencia NOT IN (SELECT NVL(Referencia,'FISCAL') FROM   Cadproduto)" + Chr(13)
    SQL = SQL + " AND    SUBSTR(LPAD(Referencia,6,'0'),1,5)||'-'||SUBSTR(LPAD(Referencia,6,'0'),6,1)NOT IN (SELECT Codigo FROM   Cadproduto)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 80
    '*****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosTmp " + Chr(13)
    SQL = SQL + " WHERE  (Codigo IS NULL OR ASCII(Codigo) = 32)" + Chr(13)
    Set TblQtd = AbreTabela.SqlSELECT(SQL)
    QtdItem = TblQtd(0)
    Set TblQtd = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 85
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_SuperusProdutosRefTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 90
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_SuperusProdutosRefTmp AS " + Chr(13)
    SQL = SQL + " SELECT SUBSTR(Codigo,1,5)||'-'||SUBSTR(Codigo,6,1)AS Codigo" + Chr(13)
    SQL = SQL + " FROM   (" + Chr(13)
    SQL = SQL + "       SELECT Codigo" + Chr(13)
    SQL = SQL + "       FROM   (" + Chr(13)
    SQL = SQL + "(SELECT Registro AS Codigo FROM   RegistroPadrao" + Chr(13)
    SQL = SQL + "              MINUS" + Chr(13)
    SQL = SQL + "              SELECT REPLACE(Codigo,'-','') FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosTmp" + Chr(13)
    SQL = SQL + "             )" + Chr(13)
    SQL = SQL + "             MINUS" + Chr(13)
    SQL = SQL + "             SELECT REPLACE(Codigo,'-','') FROM   CadProduto" + Chr(13)
    SQL = SQL + "           ) A" + Chr(13)
    SQL = SQL + "       ORDER BY Codigo DESC" + Chr(13)
    SQL = SQL + "      ) B" + Chr(13)
    SQL = SQL + " WHERE  ROWNUM<=" + CStr(QtdItem) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 100
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosRefTmp_Cod ON " + "T" + UsuarioCodigo + "_SuperusProdutosRefTmp(Codigo)COMPUTE STATISTICS NOLOGGING" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 105
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_SuperusProdutosRefSeqTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 110
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_SuperusProdutosRefSeqTmp AS" + Chr(13)
    SQL = SQL + " SELECT A.Codigo,B.Referencia" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "(SELECT  ROW_NUMBER() OVER (ORDER BY 0)  AS Linha,Codigo FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosRefTmp)A," + Chr(13)
    SQL = SQL + "(SELECT  ROW_NUMBER() OVER (ORDER BY 0)  AS Linha,Referencia FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosTmp WHERE  Codigo IS NULL) B" + Chr(13)
    SQL = SQL + " WHERE  A.Linha=B.Linha" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 115
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosRefSeqTmp_Cod ON " + "T" + UsuarioCodigo + "_SuperusProdutosRefSeqTmp(Codigo)COMPUTE STATISTICS NOLOGGING" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 120
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosRefSeqTmp_Ref ON " + "T" + UsuarioCodigo + "_SuperusProdutosRefSeqTmp(Referencia)COMPUTE STATISTICS NOLOGGING" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 125
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_SuperusProdutosTmp C SET" + Chr(13)
        SQL = SQL + " C.Codigo=(SELECT Codigo D" + Chr(13)
        SQL = SQL + "             FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosRefSeqTmp D" + Chr(13)
        SQL = SQL + "             WHERE  NVL(C.Referencia,'FISCAL')=NVL(D.Referencia,'REFERENCIA')" + Chr(13)
        SQL = SQL + "            )" + Chr(13)
        SQL = SQL + " WHERE  EXISTS(SELECT 1" + Chr(13)
        SQL = SQL + "               FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosRefSeqTmp D" + Chr(13)
        SQL = SQL + "               WHERE  NVL(C.Referencia,'FISCAL')=NVL(D.Referencia,'REFERENCIA')" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If UsuarioBanco = "PG" Then
        SQL = "UPDATE  " + "T" + UsuarioCodigo + "_SuperusProdutosTmp C SET" + Chr(13)
        SQL = SQL + " Codigo = D.Codigo" + Chr(13)
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosRefSeqTmp D" + Chr(13)
        SQL = SQL + " WHERE  NVL(C.Referencia,'FISCAL')=NVL(D.Referencia,'REFERENCIA')" + Chr(13)
        SQL = SQL + "        AND EXISTS (SELECT 1" + Chr(13)
        SQL = SQL + "                    FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosRefSeqTmp D" + Chr(13)
        SQL = SQL + "                    WHERE  NVL(C.Referencia,'FISCAL')=NVL(D.Referencia,'REFERENCIA')" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    Termometro.Value = 135
    '*****************************************************************************************************************************
    SQL = " SELECT Referencia FROM " + "T" + UsuarioCodigo + "_SuperusProdutosTmp" + Chr(13)
    SQL = SQL + " MINUS" + Chr(13)
    SQL = SQL + " SELECT  Referencia  FROM   CadProduto"
    Set TblConsExist = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    If Not (TblConsExist.EOF) Then
        TblConsExist.MoveFirst
        While Not (TblConsExist.EOF)
            '*********************************************************************************************************************
            SQL = " SELECT Codigo" + Chr(13)
            SQL = SQL + " FROM T" + UsuarioCodigo + "_RegsExist" + Chr(13)
            SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
            Set TblConsDisp = AbreTabela.SqlSELECT(SQL)
            CodDispEx = TblConsDisp("Codigo")
            CodDisp = PFormat(TblConsDisp("Codigo"), "#####-#")
            Set TblConsDisp = Nothing
            '*********************************************************************************************************************
            '*********************************************** METODO ACUMULADO ****************************************************
            '*********************************************************************************************************************
            SQL = " DELETE  " + "T" + UsuarioCodigo + "_RegsExist" + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(CodDispEx) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            '*********************************************************************************************************************
            '*********************************************************************************************************************
            
            '*********************************************************************************************************************
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_SuperusProdutosTmp SET" + Chr(13)
            SQL = SQL + " Codigo = " + MSqlStr(CodDisp) + Chr(13)
            SQL = SQL + " WHERE Referencia = " + MSqlStr(TblConsExist("Referencia")) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            TblConsExist.MoveNext
        Wend
    End If
    '*****************************************************************************************************************************
    Set TblConsExist = Nothing
    '*****************************************************************************************************************************
    SQL = "INSERT INTO CadProduto (" + Chr(13)
    SQL = SQL + "Codigo," + Chr(13)
    SQL = SQL + "Referencia," + Chr(13)
    SQL = SQL + "Nome," + Chr(13)
    SQL = SQL + "NomeComplementar," + Chr(13)
    SQL = SQL + "Unidade," + Chr(13)
    SQL = SQL + "CreditoPis," + Chr(13)
    SQL = SQL + "CreditoPisPer," + Chr(13)
    SQL = SQL + "CreditoCofins," + Chr(13)
    SQL = SQL + "CreditoCofinsPer," + Chr(13)
    SQL = SQL + "NatRec," + Chr(13)
    SQL = SQL + "Grupo," + Chr(13)
    SQL = SQL + "Departamento," + Chr(13)
    SQL = SQL + "Decreto," + Chr(13)
    SQL = SQL + "IncideFcp," + Chr(13)
    SQL = SQL + "Situacao," + Chr(13)
    SQL = SQL + "SituacaoFe," + Chr(13)
    SQL = SQL + "SintegraIcm," + Chr(13)
    SQL = SQL + "SintegraReducao," + Chr(13)
    SQL = SQL + "SintegraIpi," + Chr(13)
    SQL = SQL + "Dip," + Chr(13)
    SQL = SQL + "Ean," + Chr(13)
    SQL = SQL + "Dum14," + Chr(13)
    SQL = SQL + "Setor," + Chr(13)
    SQL = SQL + "ExIpi," + Chr(13)
    SQL = SQL + "Atividade," + Chr(13)
    SQL = SQL + "CodTipoProduto," + Chr(13)
    SQL = SQL + "TipoProduto," + Chr(13)
    SQL = SQL + "Cest," + Chr(13)
    SQL = SQL + "CodigoAnp," + Chr(13)
    SQL = SQL + "Excecao)" + Chr(13)
    SQL = SQL + "SELECT" + Chr(13)
    SQL = SQL + "Codigo," + Chr(13)
    SQL = SQL + "Referencia," + Chr(13)
    SQL = SQL + "Nome," + Chr(13)
    SQL = SQL + "NomeComplementar," + Chr(13)
    SQL = SQL + "Unidade," + Chr(13)
    SQL = SQL + "CreditoPis," + Chr(13)
    SQL = SQL + "CreditoPisPer," + Chr(13)
    SQL = SQL + "CreditoCofins," + Chr(13)
    SQL = SQL + "CreditoCofinsPer," + Chr(13)
    SQL = SQL + "NatRec," + Chr(13)
    SQL = SQL + "Grupo," + Chr(13)
    SQL = SQL + "Departamento," + Chr(13)
    SQL = SQL + "Decreto," + Chr(13)
    SQL = SQL + "NVL(IncideFcp,'0') AS IncideFcp," + Chr(13)
    SQL = SQL + "Situacao," + Chr(13)
    SQL = SQL + "SituacaoFe," + Chr(13)
    SQL = SQL + "SintegraIcm," + Chr(13)
    SQL = SQL + "SintegraReducao," + Chr(13)
    SQL = SQL + "SintegraIpi," + Chr(13)
    SQL = SQL + "TRIM(Ncm)AS Dip," + Chr(13)
    SQL = SQL + "Ean," + Chr(13)
    SQL = SQL + "Dum14," + Chr(13)
    SQL = SQL + "Setor," + Chr(13)
    SQL = SQL + "Ex_Ipi," + Chr(13)
    SQL = SQL + "TipoItem," + Chr(13)
    SQL = SQL + "CodTipoProduto," + Chr(13)
    SQL = SQL + "TipoProduto," + Chr(13)
    SQL = SQL + "Cest," + Chr(13)
    SQL = SQL + "CodigoAnp," + Chr(13)
    SQL = SQL + "Excecao" + Chr(13)
    SQL = SQL + "FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosTmp" + Chr(13)
    SQL = SQL + "WHERE  (Referencia) IN (SELECT Referencia FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosTmp" + Chr(13)
    SQL = SQL + "                        WHERE  Codigo NOT IN (SELECT Codigo FROM CadProduto) "
    SQL = SQL + "                        MINUS" + Chr(13)
    SQL = SQL + "                        SELECT  Referencia FROM   CadProduto" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + "AND   LENGTH(Codigo) = 7" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 150
    '*****************************************************************************************************************************
    SQL = "DROP  TABLE " + "T" + UsuarioCodigo + "_ProdutosAtualizaTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ProdutosAtualizaTmp AS " + Chr(13)
    SQL = SQL + "SELECT " + Chr(13)
    SQL = SQL + "Codigo," + Chr(13)
    SQL = SQL + "Referencia," + Chr(13)
    SQL = SQL + "Nome," + Chr(13)
    SQL = SQL + "NomeComplementar," + Chr(13)
    SQL = SQL + "Unidade," + Chr(13)
    SQL = SQL + "CreditoPis," + Chr(13)
    SQL = SQL + "CreditoPisPer," + Chr(13)
    SQL = SQL + "CreditoCofins," + Chr(13)
    SQL = SQL + "CreditoCofinsPer," + Chr(13)
    SQL = SQL + "NatRec," + Chr(13)
    SQL = SQL + "Grupo," + Chr(13)
    SQL = SQL + "Departamento," + Chr(13)
    SQL = SQL + "Decreto," + Chr(13)
    SQL = SQL + "NVL(IncideFcp,'0') AS IncideFcp," + Chr(13)
    SQL = SQL + "Situacao," + Chr(13)
    SQL = SQL + "SituacaoFe," + Chr(13)
    SQL = SQL + "SintegraIcm," + Chr(13)
    SQL = SQL + "SintegraReducao," + Chr(13)
    SQL = SQL + "SintegraIpi," + Chr(13)
    SQL = SQL + "TRIM(Ncm)As Dip," + Chr(13)
    SQL = SQL + "Ean," + Chr(13)
    SQL = SQL + "Dum14," + Chr(13)
    SQL = SQL + "Setor," + Chr(13)
    SQL = SQL + "Ex_Ipi," + Chr(13)
    SQL = SQL + "TipoItem," + Chr(13)
    SQL = SQL + "CodTipoProduto," + Chr(13)
    SQL = SQL + "TipoProduto," + Chr(13)
    SQL = SQL + "Cest," + Chr(13)
    SQL = SQL + "CodigoAnp," + Chr(13)
    SQL = SQL + "Excecao" + Chr(13)
    SQL = SQL + "FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosTmp" + Chr(13)
    SQL = SQL + "WHERE LENGTH(Codigo) = 7" + Chr(13)
    SQL = SQL + "MINUS" + Chr(13)
    SQL = SQL + "SELECT" + Chr(13)
    SQL = SQL + "Codigo," + Chr(13)
    SQL = SQL + "Referencia," + Chr(13)
    SQL = SQL + "Nome," + Chr(13)
    SQL = SQL + "NomeComplementar," + Chr(13)
    SQL = SQL + "Unidade," + Chr(13)
    SQL = SQL + "CreditoPis," + Chr(13)
    SQL = SQL + "CreditoPisPer," + Chr(13)
    SQL = SQL + "CreditoCofins," + Chr(13)
    SQL = SQL + "CreditoCofinsPer," + Chr(13)
    SQL = SQL + "NatRec," + Chr(13)
    SQL = SQL + "Grupo," + Chr(13)
    SQL = SQL + "Departamento," + Chr(13)
    SQL = SQL + "Decreto," + Chr(13)
    SQL = SQL + "NVL(IncideFcp,'0') AS IncideFcp," + Chr(13)
    SQL = SQL + "Situacao," + Chr(13)
    SQL = SQL + "SituacaoFe," + Chr(13)
    SQL = SQL + "SintegraIcm," + Chr(13)
    SQL = SQL + "SintegraReducao," + Chr(13)
    SQL = SQL + "SintegraIpi," + Chr(13)
    SQL = SQL + "Dip," + Chr(13)
    SQL = SQL + "Ean," + Chr(13)
    SQL = SQL + "Dum14," + Chr(13)
    SQL = SQL + "Setor," + Chr(13)
    SQL = SQL + "ExIpi," + Chr(13)
    SQL = SQL + "Atividade," + Chr(13)
    SQL = SQL + "CodTipoProduto," + Chr(13)
    SQL = SQL + "TipoProduto," + Chr(13)
    SQL = SQL + "Cest," + Chr(13)
    SQL = SQL + "CodigoAnp," + Chr(13)
    SQL = SQL + "Excecao" + Chr(13)
    SQL = SQL + "FROM   CadProduto" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosAtualIzaTmp_Cod ON " + "T" + UsuarioCodigo + "_ProdutosAtualizaTmp(Codigo)COMPUTE STATISTICS NOLOGGING" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX SuperusProdutosAtualIzaTmp_Ref ON " + "T" + UsuarioCodigo + "_ProdutosAtualizaTmp(Referencia)COMPUTE STATISTICS NOLOGGING" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = 160
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = "UPDATE CadProduto A SET(" + Chr(13)
        SQL = SQL + "A.Codigo," + Chr(13)
        SQL = SQL + "A.Referencia," + Chr(13)
        SQL = SQL + "A.Nome," + Chr(13)
        SQL = SQL + "A.NomeComplementar," + Chr(13)
        SQL = SQL + "A.Unidade," + Chr(13)
        SQL = SQL + "A.CreditoPis," + Chr(13)
        SQL = SQL + "A.CreditoPisPer," + Chr(13)
        SQL = SQL + "A.CreditoCofins," + Chr(13)
        SQL = SQL + "A.CreditoCofinsPer," + Chr(13)
        SQL = SQL + "A.NatRec," + Chr(13)
        SQL = SQL + "A.Grupo," + Chr(13)
        SQL = SQL + "A.Departamento," + Chr(13)
        SQL = SQL + "A.Decreto," + Chr(13)
        SQL = SQL + "A.IncideFcp," + Chr(13)
        SQL = SQL + "A.Situacao," + Chr(13)
        SQL = SQL + "A.SituacaoFe," + Chr(13)
        SQL = SQL + "A.SintegraIcm," + Chr(13)
        SQL = SQL + "A.SintegraReducao," + Chr(13)
        SQL = SQL + "A.SintegraIpi," + Chr(13)
        SQL = SQL + "A.Dip," + Chr(13)
        SQL = SQL + "A.Ean," + Chr(13)
        SQL = SQL + "A.Dum14," + Chr(13)
        SQL = SQL + "A.Setor," + Chr(13)
        SQL = SQL + "A.ExIpi," + Chr(13)
        SQL = SQL + "A.Atividade," + Chr(13)
        SQL = SQL + "A.CodTipoProduto," + Chr(13)
        SQL = SQL + "A.TipoProduto," + Chr(13)
        SQL = SQL + "A.Cest," + Chr(13)
        SQL = SQL + "A.CodigoAnp," + Chr(13)
        SQL = SQL + "A.Excecao)= " + Chr(13)
        SQL = SQL + "(SELECT " + Chr(13)
        SQL = SQL + "B.Codigo," + Chr(13)
        SQL = SQL + "B.Referencia," + Chr(13)
        SQL = SQL + "SUBSTR(B.Nome,1,38) AS Nome," + Chr(13)
        SQL = SQL + "B.NomeComplementar," + Chr(13)
        SQL = SQL + "B.Unidade," + Chr(13)
        SQL = SQL + "B.CreditoPis," + Chr(13)
        SQL = SQL + "B.CreditoPisPer," + Chr(13)
        SQL = SQL + "B.CreditoCofins," + Chr(13)
        SQL = SQL + "B.CreditoCofinsPer," + Chr(13)
        SQL = SQL + "B.NatRec," + Chr(13)
        SQL = SQL + "B.Grupo," + Chr(13)
        SQL = SQL + "B.Departamento," + Chr(13)
        SQL = SQL + "B.Decreto," + Chr(13)
        SQL = SQL + "NVL(B.IncideFcp,'0') AS IncideFcp," + Chr(13)
        SQL = SQL + "B.Situacao," + Chr(13)
        SQL = SQL + "B.SituacaoFe," + Chr(13)
        SQL = SQL + "B.SintegraIcm," + Chr(13)
        SQL = SQL + "B.SintegraReducao," + Chr(13)
        SQL = SQL + "B.SintegraIpi," + Chr(13)
        SQL = SQL + "TRIM(B.Dip)As Dip," + Chr(13)
        SQL = SQL + "B.Ean," + Chr(13)
        SQL = SQL + "B.Dum14," + Chr(13)
        SQL = SQL + "B.Setor," + Chr(13)
        SQL = SQL + "B.Ex_Ipi," + Chr(13)
        SQL = SQL + "B.TipoItem," + Chr(13)
        SQL = SQL + "B.CodTipoProduto," + Chr(13)
        SQL = SQL + "B.TipoProduto," + Chr(13)
        SQL = SQL + "B.Cest," + Chr(13)
        SQL = SQL + "B.CodigoAnp," + Chr(13)
        SQL = SQL + "B.Excecao" + Chr(13)
        SQL = SQL + "FROM   " + "T" + UsuarioCodigo + "_ProdutosAtualizaTmp B" + Chr(13)
        SQL = SQL + " WHERE  A.Referencia=B.Referencia" + Chr(13)
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " WHERE  EXISTS(SELECT 1 FROM   " + "T" + UsuarioCodigo + "_ProdutosAtualizaTmp B " + Chr(13)
        SQL = SQL + "               WHERE  A.Referencia=B.Referencia" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If UsuarioBanco = "PG" Then
        SQL = " SELECT" + Chr(13)
        SQL = SQL + "Codigo," + Chr(13)
        SQL = SQL + "Referencia," + Chr(13)
        SQL = SQL + "SUBSTR(Nome,1,38) AS Nome," + Chr(13)
        SQL = SQL + "NomeComplementar," + Chr(13)
        SQL = SQL + "Unidade," + Chr(13)
        SQL = SQL + "CreditoPis," + Chr(13)
        SQL = SQL + "CreditoPisPer," + Chr(13)
        SQL = SQL + "CreditoCofins," + Chr(13)
        SQL = SQL + "CreditoCofinsPer," + Chr(13)
        SQL = SQL + "NatRec," + Chr(13)
        SQL = SQL + "Grupo," + Chr(13)
        SQL = SQL + "Departamento," + Chr(13)
        SQL = SQL + "Decreto," + Chr(13)
        SQL = SQL + "IncideFcp," + Chr(13)
        SQL = SQL + "Situacao," + Chr(13)
        SQL = SQL + "SituacaoFe," + Chr(13)
        SQL = SQL + "SintegraIcm," + Chr(13)
        SQL = SQL + "SintegraReducao," + Chr(13)
        SQL = SQL + "SintegraIpi," + Chr(13)
        SQL = SQL + "TRIM(Dip) AS Dip," + Chr(13)
        SQL = SQL + "Ean," + Chr(13)
        SQL = SQL + "Dum14," + Chr(13)
        SQL = SQL + "Setor," + Chr(13)
        SQL = SQL + "Ex_Ipi AS ExIpi," + Chr(13)
        SQL = SQL + "TipoItem AS Atividade," + Chr(13)
        SQL = SQL + "CodTipoProduto," + Chr(13)
        SQL = SQL + "TipoProduto," + Chr(13)
        SQL = SQL + "Cest," + Chr(13)
        SQL = SQL + "CodigoAnp," + Chr(13)
        SQL = SQL + "Excecao" + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ProdutosAtualizaTmp" + Chr(13)
        '*************************************************************************************************************************
        SQL = SQL + " MINUS" + Chr(13)
        '*************************************************************************************************************************
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Codigo," + Chr(13)
        SQL = SQL + " Referencia," + Chr(13)
        SQL = SQL + " Nome," + Chr(13)
        SQL = SQL + " NomeComplementar," + Chr(13)
        SQL = SQL + " Unidade," + Chr(13)
        SQL = SQL + " CreditoPis," + Chr(13)
        SQL = SQL + " CreditoPisPer," + Chr(13)
        SQL = SQL + " CreditoCofins," + Chr(13)
        SQL = SQL + " CreditoCofinsPer," + Chr(13)
        SQL = SQL + " NatRec," + Chr(13)
        SQL = SQL + " Grupo," + Chr(13)
        SQL = SQL + " Departamento," + Chr(13)
        SQL = SQL + " Decreto," + Chr(13)
        SQL = SQL + " NVL(IncideFcp,'0') AS IncideFcp," + Chr(13)
        SQL = SQL + " Situacao," + Chr(13)
        SQL = SQL + " SituacaoFe," + Chr(13)
        SQL = SQL + " SintegraIcm," + Chr(13)
        SQL = SQL + " SintegraReducao," + Chr(13)
        SQL = SQL + " SintegraIpi," + Chr(13)
        SQL = SQL + " Dip," + Chr(13)
        SQL = SQL + " Ean," + Chr(13)
        SQL = SQL + " Dum14," + Chr(13)
        SQL = SQL + " Setor," + Chr(13)
        SQL = SQL + " ExIpi," + Chr(13)
        SQL = SQL + " Atividade," + Chr(13)
        SQL = SQL + " CodTipoProduto," + Chr(13)
        SQL = SQL + " TipoProduto," + Chr(13)
        SQL = SQL + " Cest," + Chr(13)
        SQL = SQL + " CodigoAnp," + Chr(13)
        SQL = SQL + " Excecao" + Chr(13)
        SQL = SQL + " FROM   CadProduto" + Chr(13)
        '*************************************************************************************************************************
        TermometroII_Value = 0
        TermometroII.Min = 0
        TermometroII.Value = 0
        TermometroII.Max = PSqlCount(SQL) / 100
        TermometroII.Visible = True
        '*************************************************************************************************************************
        Set TblConsExist = AbreTabela.SqlSELECT(SQL)
        '*************************************************************************************************************************
        If Not (TblConsExist.EOF) Then
            TblConsExist.MoveFirst
            While Not (TblConsExist.EOF)
                '*****************************************************************************************************************
                TermometroII_Value = TermometroII_Value + 1
                TermometroII.Value = TermometroII_Value / 100
                '*****************************************************************************************************************
                SQL = " UPDATE  CadProduto SET" + Chr(13)
                SQL = SQL + " Codigo = " + MSqlStr(TblConsExist("Codigo")) + "," + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(TblConsExist("Nome")) + "," + Chr(13)
                SQL = SQL + " NomeComplementar = " + MSqlStr(TblConsExist("NomeComplementar")) + "," + Chr(13)
                SQL = SQL + " Unidade = " + MSqlStr(TblConsExist("Unidade")) + "," + Chr(13)
                SQL = SQL + " CreditoPis = " + MSqlStr(TblConsExist("CreditoPis")) + "," + Chr(13)
                SQL = SQL + " CreditoPisPer = " + MSqlNum(TblConsExist("CreditoPisPer")) + "," + Chr(13)
                SQL = SQL + " CreditoCofins = " + MSqlStr(TblConsExist("CreditoCofins")) + "," + Chr(13)
                SQL = SQL + " CreditoCofinsPer = " + MSqlNum(TblConsExist("CreditoCofinsPer")) + "," + Chr(13)
                SQL = SQL + " NatRec = " + MSqlStr(TblConsExist("NatRec")) + "," + Chr(13)
                SQL = SQL + " Grupo = " + MSqlStr(TblConsExist("Grupo")) + "," + Chr(13)
                SQL = SQL + " Departamento = " + MSqlStr(TblConsExist("Departamento")) + "," + Chr(13)
                SQL = SQL + " Decreto = " + MSqlStr(TblConsExist("Decreto")) + "," + Chr(13)
                SQL = SQL + " IncideFcp = " + MSqlStr(TblConsExist("IncideFcp")) + "," + Chr(13)
                SQL = SQL + " Situacao = " + MSqlStr(TblConsExist("Situacao")) + "," + Chr(13)
                SQL = SQL + " SituacaoFe = " + MSqlStr(TblConsExist("SituacaoFe")) + "," + Chr(13)
                SQL = SQL + " SintegraIcm = " + MSqlStr(MSqlNum("SintegraIcm")) + "," + Chr(13)
                SQL = SQL + " SintegraReducao = " + MSqlNum(TblConsExist("SintegraReducao")) + "," + Chr(13)
                SQL = SQL + " SintegraIpi = " + MSqlNum(TblConsExist("SintegraIpi")) + "," + Chr(13)
                SQL = SQL + " Dip = " + MSqlStr(TblConsExist("Dip")) + "," + Chr(13)
                SQL = SQL + " Ean = " + MSqlStr(TblConsExist("Ean")) + "," + Chr(13)
                SQL = SQL + " Dum14 = " + MSqlStr(TblConsExist("Dum14")) + "," + Chr(13)
                SQL = SQL + " Setor = " + MSqlStr(TblConsExist("Setor")) + "," + Chr(13)
                SQL = SQL + " ExIpi = " + MSqlStr(TblConsExist("ExIpi")) + "," + Chr(13)
                SQL = SQL + " Atividade = " + MSqlStr(TblConsExist("Atividade")) + "," + Chr(13)
                SQL = SQL + " CodTipoProduto = " + MSqlStr(TblConsExist("CodTipoProduto")) + "," + Chr(13)
                SQL = SQL + " TipoProduto = " + MSqlStr(TblConsExist("TipoProduto")) + "," + Chr(13)
                SQL = SQL + " Cest = " + MSqlStr(TblConsExist("Cest")) + "," + Chr(13)
                SQL = SQL + " CodigoAnp = " + MSqlStr(TblConsExist("CodigoAnp")) + "," + Chr(13)
                SQL = SQL + " Excecao = " + MSqlStr(TblConsExist("Excecao")) + " " + Chr(13)
                SQL = SQL + " WHERE Referencia = " + MSqlStr(TblConsExist("Referencia"))
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                TblConsExist.MoveNext
                '*****************************************************************************************************************
            Wend
        End If
        '*************************************************************************************************************************
        Set TblConsExist = Nothing
        '*************************************************************************************************************************
        TermometroII.Visible = False
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
        
    

    '*****************************************************************************************************************************
    SQL = "UPDATE CadProduto A SET " + Chr(13)
    SQL = SQL + "IncideFcp = " + Chr(13)
    SQL = SQL + "(SELECT " + Chr(13)
    SQL = SQL + "           B.IncideFcp" + Chr(13)
    SQL = SQL + "           FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosTmp B" + Chr(13)
    SQL = SQL + "           WHERE  A.Referencia=B.Referencia" + Chr(13)
    SQL = SQL + "          )" + Chr(13)
    SQL = SQL + " WHERE  EXISTS(SELECT 1 FROM   " + "T" + UsuarioCodigo + "_SuperusProdutosTmp B" + Chr(13)
    SQL = SQL + "               WHERE  A.Referencia=B.Referencia" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    
    
    
    '*****************************************************************************************************************************
    SQL = "UPDATE CadProduto SET " + Chr(13)
    SQL = SQL + " IncideFcp = '0'" + Chr(13)
    SQL = SQL + " WHERE  IncideFcp IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    
    '*****************************************************************************************************************************
    Termometro.Value = 200
    '*****************************************************************************************************************************
    Termometro.Visible = False
    '*****************************************************************************************************************************
End Sub

Private Sub ListaEmpresa_Click()
    Dim OpcaoImport As Integer
    Dim Mod1 As String
    If ClickOk = True Then Exit Sub
    Screen.MousePointer = vbHourglass
    OpcaoImport = 0
    Mod1 = ""
    If ChkTipo(1).Value = 1 Then
        Mod1 = "'E'"
        OpcaoImport = OpcaoImport + 1
    End If
    If (ChkTipo(2).Value = 1 Or ChkTipo(3).Value = 1) Then
        If OpcaoImport <> 0 Then Mod1 = Mod1 + ","
        Mod1 = Mod1 + "'S'"
        OpcaoImport = OpcaoImport + 1
    End If
    If (ChkTipo(4).Value = 1 Or ChkTipo(6).Value = 1) Then
        If OpcaoImport <> 0 Then Mod1 = Mod1 + ","
        Mod1 = Mod1 + "'M'"
        OpcaoImport = OpcaoImport + 1
    End If
    If Mod1 <> "" Then
        For Emp = 0 To ListaEmpresa.ListCount - 1
            If ListaEmpresa.Selected(Emp) = True Then
                 SQL = " SELECT COUNT(*) FROM " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
                 SQL = SQL + " WHERE DataInicial BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   DataFinal BETWEEN " + MSqlDat(MDataPri(TxtDataIni)) + " AND " + MSqlDat(MDataUlt(TxtDataFin)) + Chr(13)
                 SQL = SQL + " AND   Tipo = " + MSqlStr("Fis") + Chr(13)
                 SQL = SQL + " AND   Loja = " + MSqlNum(Left(ListaEmpresa.List(Emp), 2)) + Chr(13)
                 SQL = SQL + " AND   Bloqueio_Linner = 'X'" + Chr(13)
                 If OpcaoImport <> 0 Then
                    SQL = SQL + " AND (Modulo IN (" + Mod1 + ")) " + Chr(13)
                 End If
                 Set TblCons = AbreTabela.SqlSELECT(SQL)
                 If TblCons(0) <> 0 Then
                     Me.Hide
                     MsgBox "Existe Fechamento para a Empresa Marcada !!!" + Chr(13) + "Efetuar Desbloqueio pelo caminho:" + Chr(13) + "Operacionais -> Bloquear/Desbloquear Manutenção de Registros", , Me.Caption
                     Me.Show
                     Set TblCons = Nothing
                     ListaEmpresa.Selected(Emp) = False
                 End If
            End If
        Next Emp
    End If
    If ListaEmpresa.ListIndex >= 0 Then
        If ListaEmpresa.Selected(ListaEmpresa.ListIndex) = False Then
           LimpaListaEmpresa
        End If
    End If
    If TxtChave.Visible = True And ListaChave.ListCount = 0 Then
      CmdOK.Enabled = False
      CmdExcluir.Enabled = False
    End If
    TestaChk
    Screen.MousePointer = 0
End Sub
Private Sub LimpaListaEmpresa()
1000
    For A = 0 To ListaChave.ListCount - 1
        If MVal(Left(ListaChave.List(A), 2)) = MVal(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) Then
           ListaChave.RemoveItem (A)
           GoTo 1000
        End If
    Next A
End Sub
Private Sub VerificaInconsistencia()
        Titulo = Me.Caption
        Me.Caption = "AGUARDE ANALISANDO... ": DoEvents
        Screen.MousePointer = vbHourglass
        Arq = PastaLinner + "INCONSISTENCIA_CADASTRO.TXT"
        Open Arq For Output As #1
        '----------------------------------------------------------------------------
        Print #1, "INCONSISTÊNCIAS... "
        Print #1,
        Print #1, "PARA CADA BLOCO EXISTE A DESCRIÇÃO DA OCORRÊNCIA, VERIFIQUE !!!"
        Print #1,
        '*********************************************************************************************************************
        '*********************************************************************************************************************
        '*********************************************************************************************************************
        ' ROTINA DESTINATARIO E FORNECEDOR
        ' CNPJ/CPF VAZIO
        '*********************************************************************************************************************
        '*********************************************************************************************************************
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "  D.CnpjCpf" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE D.CnpjCpf IS NULL" + Chr(13)
        SQL = SQL + "   AND D.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CnpjCpf" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome    AS Nome," + Chr(13)
        SQL = SQL + "        F.CnpjCpf" + Chr(13)
        SQL = SQL + " FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE CnpjCpf IS NULL" + Chr(13)
        SQL = SQL + "   AND F.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CnpjCpf" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        CNPJ/CPF                        "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(TblCons("CodSuperus") + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CnpjCpf") + Space(32), 32)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CNPJ/CPF INCONSISTÊNTE, EM BRANCO.                "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CNPJ/CPF FORA DO FORMATO OU INCOERENTE
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "  D.CnpjCpf" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (D.CnpjCpf = '00.000.000/0000-00' OR D.CnpjCpf = '000.000.000-00' OR" + Chr(13)
        SQL = SQL + "        D.CnpjCpf = '..-' OR D.CnpjCpf = '../-')" + Chr(13)
        SQL = SQL + "    AND C.Codigo = D.Codigo" + Chr(13)
        SQL = SQL + "    AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "    AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "    AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CnpjCpf" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome    AS Nome," + Chr(13)
        SQL = SQL + "        F.CnpjCpf" + Chr(13)
        SQL = SQL + " FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (F.CnpjCpf = '00.000.000/0000-00' OR F.CnpjCpf = '000.000.000-00' OR" + Chr(13)
        SQL = SQL + "        F.CnpjCpf = '..-' OR F.CnpjCpf = '../-')" + Chr(13)
        SQL = SQL + "   AND F.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CnpjCpf" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        CNPJ/CPF                        "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CnpjCpf") + Space(32), 32)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CNPJ/CPF INCONSISTÊNTE, ZERADO OU EM BRANCO.      "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' IE/RG VAZIO OU ZERADO
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "   C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "   D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "   COALESCE(D.IERG, 'EM BRANCO') AS IERG" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (D.IERG IS NULL OR D.IERG = '0')" + Chr(13)
        SQL = SQL + "   AND D.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.IERG" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome    AS Nome," + Chr(13)
        SQL = SQL + "        COALESCE(F.IERG, 'EM BRANCO') AS IERG" + Chr(13)
        SQL = SQL + "   FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "        CodPessoas C" + Chr(13)
        SQL = SQL + "  WHERE (F.IERG IS NULL OR F.IERG = '0')" + Chr(13)
        SQL = SQL + "    AND F.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "    AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "    AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "    AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.IERG" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        IE                              "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("IERG") + Space(32), 32)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA IE INCONSISTÊNTE, ZERADO OU EM BRANCO.            "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CodPais VAZIO OU ZERADO, CASO EXTERIOR IGNORE ESTA ADVERTENCIA
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "  COALESCE(D.CodPais,'EM BRANCO') AS CodPais" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (D.CodPais IS NULL OR D.CodPais = '0')" + Chr(13)
        SQL = SQL + "   AND C.Codigo = D.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "            C.Pessoas," + Chr(13)
        SQL = SQL + "            D.Nome," + Chr(13)
        SQL = SQL + "            D.CodPais" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome    AS Nome," + Chr(13)
        SQL = SQL + "        COALESCE(F.CodPais, 'EM BRANCO') AS CodPais" + Chr(13)
        SQL = SQL + "   FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "        CodPessoas C" + Chr(13)
        SQL = SQL + "  WHERE (F.CodPais IS NULL" + Chr(13)
        SQL = SQL + "         OR F.CodPais = '0')" + Chr(13)
        SQL = SQL + "    AND C.Codigo = F.Codigo" + Chr(13)
        SQL = SQL + "    AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + "    AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "    AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CodPais" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        Código País                     "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CodPais") + Space(32), 32)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CÓDIGO PAÍS INCONSISTÊNTE, ZERADO OU EM BRANCO.   "
            Print #1, "--------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CodPais BRASIL, SEM CodMunicipio
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo  AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome    AS Nome," + Chr(13)
        SQL = SQL + "  D.CodPais AS CodPais," + Chr(13)
        SQL = SQL + "  COALESCE(D.CodMunicipio, 'EM BRANCO') AS Municipio" + Chr(13)
        SQL = SQL + "  FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "       CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (CodMunicipio = '0' Or CodMunicipio IS NULL)" + Chr(13)
        SQL = SQL + "   AND CodPais = '1058'" + Chr(13)
        SQL = SQL + "   AND D.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CodPais," + Chr(13)
        SQL = SQL + "          D.CodMunicipio" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome         AS Nome," + Chr(13)
        SQL = SQL + "        F.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "        COALESCE(F.CodMunicipio, 'EM BRANCO') AS Municipio" + Chr(13)
        SQL = SQL + " FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE (F.CodMunicipio = '0' Or F.CodMunicipio IS NULL)" + Chr(13)
        SQL = SQL + "   AND F.CodPais = '1058'" + Chr(13)
        SQL = SQL + "   AND F.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CodPais," + Chr(13)
        SQL = SQL + "          F.CodMunicipio" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        Código País     Município        "
            Print #1, "---------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CodPais") + Space(16), 16);
                Print #1, Left(TblCons("Municipio") + Space(13), 13)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CÓDIGO PAÍS BRASIL E MUNICÍPIO ZERADO OU EM BRANCO."
            Print #1, "---------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CodMunicipio FORA DA SEQUENCIA CORRETA
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome         AS Nome," + Chr(13)
        SQL = SQL + "  D.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "  D.CodMunicipio AS Municipio" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas      C" + Chr(13)
        SQL = SQL + " WHERE LENGTH(D.CodMunicipio) <> 7" + Chr(13)
        SQL = SQL + "   AND D.CodMunicipio <> '0'" + Chr(13)
        SQL = SQL + "   AND D.Codigo = C.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CodPais," + Chr(13)
        SQL = SQL + "          D.CodMunicipio" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome         AS Nome," + Chr(13)
        SQL = SQL + "        F.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "        F.CodMunicipio AS Municipio" + Chr(13)
        SQL = SQL + "   FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "        CodPessoas C" + Chr(13)
        SQL = SQL + "  WHERE LENGTH(F.CodMunicipio) <> 7" + Chr(13)
        SQL = SQL + "    AND F.CodMunicipio <> '0'" + Chr(13)
        SQL = SQL + "    AND C.Codigo = F.Codigo" + Chr(13)
        SQL = SQL + "    AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "    AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "    AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CodPais," + Chr(13)
        SQL = SQL + "          F.CodMunicipio" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        Código País     Município    "
            Print #1, "-----------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CodPais") + Space(16), 16);
                Print #1, Left(TblCons("Municipio") + Space(13), 13)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CÓDIGO PAÍS BRASIL E MUNICÍPIO INCORRETO.      "
            Print #1, "-----------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' CodMunicipio BRASIL INCOERENTE
        '*********************************************************************************************************************
        SQL = " SELECT D.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "  C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "  D.Nome         AS Nome," + Chr(13)
        SQL = SQL + "  D.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "  D.CodMunicipio AS Municipio" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE D.CodMunicipio = '9999999'" + Chr(13)
        SQL = SQL + "   AND D.CodPais = '1058'" + Chr(13)
        SQL = SQL + "   AND C.Codigo = D.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'DES'" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CodPais," + Chr(13)
        SQL = SQL + "          D.CodMunicipio" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT F.Codigo       AS CodLinner," + Chr(13)
        SQL = SQL + "        C.Pessoas      AS CodSuperus," + Chr(13)
        SQL = SQL + "        F.Nome         AS Nome," + Chr(13)
        SQL = SQL + "        F.CodPais      AS CodPais," + Chr(13)
        SQL = SQL + "        F.CodMunicipio AS Municipio" + Chr(13)
        SQL = SQL + " FROM CadFornecedor F," + Chr(13)
        SQL = SQL + "      CodPessoas C" + Chr(13)
        SQL = SQL + " WHERE F.CodMunicipio = '9999999'" + Chr(13)
        SQL = SQL + "   AND F.CodPais = '1058'" + Chr(13)
        SQL = SQL + "   AND C.Codigo = F.Codigo" + Chr(13)
        SQL = SQL + "   AND C.Pessoas <> 0" + Chr(13)
        SQL = SQL + "   AND C.Pessoas IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Pessoas" + Link + ")" + Chr(13)
        SQL = SQL + "   AND C.Tipo = 'FOR'" + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo," + Chr(13)
        SQL = SQL + "          C.Pessoas," + Chr(13)
        SQL = SQL + "          F.Nome," + Chr(13)
        SQL = SQL + "          F.CodPais," + Chr(13)
        SQL = SQL + "          F.CodMunicipio" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Código_Linner    Código_Superus   Nome                                        Código País     Município    "
            Print #1, "-----------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("CodLinner") + Space(17), 17);
                Print #1, Left(CStr(TblCons("CodSuperus")) + Space(17), 17);
                Print #1, Left(TblCons("Nome") + Space(44), 44);
                Print #1, Left(TblCons("CodPais") + Space(16), 16);
                Print #1, Left(TblCons("Municipio") + Space(13), 13)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE PESSOA(S) ACIMA CONSTA CÓDIGO PAÍS BRASIL E MUNICÍPIO PARA EXTERIOR.  "
            Print #1, "-----------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' Ecf
        ' Modelo NULL
        '*********************************************************************************************************************
        SQL = " SELECT Empresa," + Chr(13)
        SQL = SQL + "  Ecf," + Chr(13)
        SQL = SQL + "  COALESCE(Modelo, 'EM BRANCO') AS Modelo" + Chr(13)
        SQL = SQL + " FROM LivEcf" + Chr(13)
        SQL = SQL + " WHERE Modelo IS NULL" + Chr(13)
        SQL = SQL + " AND TO_NUMBER(Ecf) IN (SELECT DISTINCT Pdv FROM " + CaminhoSistemaTerceiros + ".Lojas_Pdv" + Link + ")" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Empresa   ECF   Modelo                                                       "
            Print #1, "-----------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(TblCons("Ecf") + Space(6), 6);
                Print #1, Left(TblCons("Modelo") + Space(51), 51)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) DE ECF(S) ACIMA CONSTA MODELO EM BRANCO.   "
            Print #1, "-----------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' Produto
        ' NatRec NULL
        '*********************************************************************************************************************
        SQL = " SELECT * FROM (" + Chr(13)
        SQL = SQL + " SELECT Codigo," + Chr(13)
        SQL = SQL + "        Referencia," + Chr(13)
        SQL = SQL + "        Nome," + Chr(13)
        SQL = SQL + "        COALESCE(NatRec,'EM BRANCO') AS NatRec" + Chr(13)
        SQL = SQL + "   FROM CadProduto" + Chr(13)
        SQL = SQL + "  WHERE (NatRec = '0'" + Chr(13)
        SQL = SQL + "     OR NatRec IS NULL)" + Chr(13)
        SQL = SQL + "    AND TO_NUMBER(Referencia) IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Produtos" + Link + ")" + Chr(13)
        SQL = SQL + "  UNION" + Chr(13)
        SQL = SQL + " SELECT Codigo," + Chr(13)
        SQL = SQL + "        Referencia," + Chr(13)
        SQL = SQL + "        Nome," + Chr(13)
        SQL = SQL + "        'EM BRANCO' As NatRec" + Chr(13)
        SQL = SQL + "   FROM CadProduto" + Chr(13)
        SQL = SQL + "  WHERE Codigo NOT IN (SELECT DISTINCT Produto FROM CadProdutoNatRec)" + Chr(13)
        SQL = SQL + " AND   INSTR(Referencia , 'FISCAL') = 0" + Chr(13)
        SQL = SQL + "    AND TO_NUMBER(Referencia) IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Produtos" + Link + ")) A" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Produto_Linner   Produto_Superus   Nome                                              NatRec   "
            Print #1, "----------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Codigo") + Space(17), 17);
                Print #1, Left(TblCons("Referencia") + Space(18), 18);
                Print #1, Left(TblCons("Nome") + Space(50), 50);
                Print #1, Left(TblCons("NatRec") + Space(9), 9)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) ACIMA CONSTA PRODUTO(S) COM NATREC EM BRANCO.               "
            Print #1, "----------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        ' COM NCM NULL OU ZERADO
        '*********************************************************************************************************************
        SQL = " SELECT Codigo," + Chr(13)
        SQL = SQL + "  Referencia," + Chr(13)
        SQL = SQL + "  Nome," + Chr(13)
        SQL = SQL + "  COALESCE(Dip,'EM BRANCO') AS Dip" + Chr(13)
        SQL = SQL + " FROM CadProduto" + Chr(13)
        SQL = SQL + " WHERE (Dip IS NULL" + Chr(13)
        SQL = SQL + " OR Dip = '0')" + Chr(13)
        SQL = SQL + " AND   INSTR(Referencia , 'FISCAL') = 0" + Chr(13)
        SQL = SQL + " AND TO_NUMBER(Referencia) IN (SELECT Codigo FROM " + CaminhoSistemaTerceiros + ".Produtos" + Link + ")" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '*********************************************************************************************************************
        If Not (TblCons.EOF) Then
            Print #1,
            Print #1, "Produto_Linner   Produto_Superus   Nome                                              NCM            "
            Print #1, "----------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Codigo") + Space(17), 17);
                Print #1, Left(TblCons("Referencia") + Space(18), 18);
                Print #1, Left(TblCons("Nome") + Space(50), 50);
                Print #1, Left(TblCons("Dip") + Space(16), 16)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA O(S) CADASTRO(S) ACIMA CONSTA PRODUTO(S) COM NCM EM BRANCO OU ZERADO.              "
            Print #1, "----------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
        '*********************************************************************************************************************
        Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
        Print #1, "OBS: PARA CADA BLOCO DE OCORRÊNCIAS ACIMA, É LIMITADO A 20000 LINHA."
        Close
        Me.Caption = Titulo
        Screen.MousePointer = 0
        RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
        '*********************************************************************************************************************
End Sub
Private Sub CmdBlq_Click()
    FrmLivOperRxSuperusLib.Show
    Unload Me
End Sub
Private Sub CmdBlqSair_Click()
    FraBlock.Visible = False
End Sub
Private Sub CmdExcluir_Click()
    FrmLivOperRxSuperusExcluir.Show
    Unload Me
End Sub
Private Sub cmdLiberar_Click()
    FrmLivOperRxSuperusLib.Show
    Unload Me
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    LibUnLock
    ServerOk = ""
    Arq = "C:\Linner\CRIAUSER.SQL"
    If ArquivExiste(Arq) Then Kill Arq
    '****************************************************************************************************************************
    NvlGems
    '****************************************************************************************************************************
End Sub


