VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCapProcessoBaixa 
   Caption         =   "Cadastro de Processos do Contas a Pagar-Baixas"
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
   Icon            =   "FrmCapProcessoBaixa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5955
      Left            =   90
      TabIndex        =   0
      Top             =   360
      Width           =   11355
      Begin VB.Frame FraDevedor 
         Height          =   4995
         Left            =   10230
         TabIndex        =   116
         Top             =   4800
         Width           =   5835
         Begin VB.ListBox ListaDevedor 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3690
            Left            =   90
            TabIndex        =   117
            Top             =   660
            Width           =   5650
         End
         Begin Threed.SSCommand CmdSairDevedor 
            Height          =   480
            Left            =   90
            TabIndex        =   118
            ToolTipText     =   "Fechar os Documentos a Receber"
            Top             =   4410
            Width           =   5670
            _Version        =   65536
            _ExtentX        =   10001
            _ExtentY        =   847
            _StockProps     =   78
            BevelWidth      =   3
            AutoSize        =   1
            Picture         =   "FrmCapProcessoBaixa.frx":030A
         End
         Begin VB.Label Label19 
            BackColor       =   &H80000002&
            Caption         =   "REGISTRO DOCUMENTO EMISSÃO VENCIMENTO        VALOR"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000E&
            Height          =   225
            Left            =   90
            TabIndex        =   120
            Top             =   450
            Width           =   5655
         End
         Begin VB.Label Label20 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "DOCUMENTOS A RECEBER DO FORNECEDOR"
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
            Height          =   285
            Left            =   180
            TabIndex        =   119
            Top             =   150
            Width           =   5505
         End
      End
      Begin VB.Timer Timer1 
         Interval        =   500
         Left            =   600
         Top             =   5460
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   90
         TabIndex        =   91
         Top             =   5070
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSFrame SSFrame6 
         Height          =   1395
         Left            =   60
         TabIndex        =   1
         Top             =   120
         Width           =   5475
         _Version        =   65536
         _ExtentX        =   9657
         _ExtentY        =   2461
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtOrigem 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   5040
            MaxLength       =   2
            TabIndex        =   7
            Top             =   120
            Width           =   350
         End
         Begin VB.TextBox TxtEmpresa 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3120
            Locked          =   -1  'True
            MaxLength       =   2
            TabIndex        =   5
            Top             =   120
            Width           =   350
         End
         Begin VB.TextBox TxtDuplicata 
            Height          =   285
            Left            =   4140
            MaxLength       =   10
            TabIndex        =   15
            Top             =   705
            Width           =   1255
         End
         Begin VB.TextBox TxtBanco 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1260
            MaxLength       =   3
            TabIndex        =   17
            Top             =   1020
            Width           =   500
         End
         Begin VB.TextBox TxtEspecie 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2400
            MaxLength       =   2
            TabIndex        =   13
            Top             =   720
            Width           =   350
         End
         Begin VB.TextBox TxtDocumento 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1260
            MaxLength       =   8
            TabIndex        =   12
            Top             =   720
            Width           =   1139
         End
         Begin VB.TextBox TxtFornecedor 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1260
            MaxLength       =   7
            TabIndex        =   9
            Top             =   420
            Width           =   791
         End
         Begin VB.TextBox TxtProcesso 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1260
            MaxLength       =   9
            TabIndex        =   3
            Top             =   120
            Width           =   1023
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "&Origem :"
            Height          =   210
            Left            =   4320
            TabIndex        =   6
            Top             =   120
            Width           =   600
         End
         Begin VB.Label LblEmpresa 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa :"
            Height          =   210
            Left            =   2400
            TabIndex        =   4
            Top             =   120
            Width           =   720
         End
         Begin VB.Label LblDuplicata 
            AutoSize        =   -1  'True
            Caption         =   "&Duplicata :"
            Height          =   210
            Left            =   3060
            TabIndex        =   14
            Top             =   720
            Width           =   750
         End
         Begin VB.Label LblBancoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1750
            TabIndex        =   18
            Top             =   1020
            Width           =   3650
         End
         Begin VB.Label LblBanco 
            AutoSize        =   -1  'True
            Caption         =   "&Banco :"
            Height          =   210
            Left            =   120
            TabIndex        =   16
            Top             =   1020
            Width           =   555
         End
         Begin VB.Label LblDocumento 
            AutoSize        =   -1  'True
            Caption         =   "&Documento :"
            Height          =   210
            Left            =   120
            TabIndex        =   11
            Top             =   720
            Width           =   900
         End
         Begin VB.Label LblFornecedorDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2040
            TabIndex        =   10
            Top             =   420
            Width           =   3375
         End
         Begin VB.Label LblFornecedor 
            AutoSize        =   -1  'True
            Caption         =   "&Fornecedor :"
            Height          =   210
            Left            =   120
            TabIndex        =   8
            Top             =   420
            Width           =   930
         End
         Begin VB.Label LblProcesso 
            AutoSize        =   -1  'True
            Caption         =   "&Processo :"
            Height          =   210
            Left            =   120
            TabIndex        =   2
            Top             =   120
            Width           =   780
         End
      End
      Begin Threed.SSFrame SSFrame5 
         Height          =   915
         Left            =   60
         TabIndex        =   42
         Top             =   4080
         Width           =   5475
         _Version        =   65536
         _ExtentX        =   9657
         _ExtentY        =   1614
         _StockProps     =   14
         Caption         =   "Datas"
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin VB.TextBox TxtProgramacao 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4140
            MaxLength       =   10
            TabIndex        =   50
            Top             =   480
            Width           =   1255
         End
         Begin VB.TextBox TxtVencimento 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1080
            MaxLength       =   10
            TabIndex        =   48
            Top             =   480
            Width           =   1255
         End
         Begin VB.TextBox TxtEntrada 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4140
            MaxLength       =   10
            TabIndex        =   46
            Top             =   180
            Width           =   1255
         End
         Begin VB.TextBox TxtEmissao 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1080
            MaxLength       =   10
            TabIndex        =   44
            Top             =   180
            Width           =   1255
         End
         Begin VB.Label LblProgramacao 
            AutoSize        =   -1  'True
            Caption         =   "&Programação :"
            Height          =   210
            Left            =   2940
            TabIndex        =   49
            Top             =   540
            Width           =   1050
         End
         Begin VB.Label LblVencimento 
            AutoSize        =   -1  'True
            Caption         =   "&Vencimento :"
            Height          =   210
            Left            =   120
            TabIndex        =   47
            Top             =   540
            Width           =   945
         End
         Begin VB.Label LblEntrada 
            AutoSize        =   -1  'True
            Caption         =   "&Entrada :"
            Height          =   210
            Left            =   2940
            TabIndex        =   45
            Top             =   240
            Width           =   645
         End
         Begin VB.Label LblEmissao 
            AutoSize        =   -1  'True
            Caption         =   "&Emissao :"
            Height          =   210
            Left            =   120
            TabIndex        =   43
            Top             =   240
            Width           =   690
         End
      End
      Begin Threed.SSFrame SSFrame4 
         Height          =   1275
         Left            =   60
         TabIndex        =   19
         Top             =   1500
         Width           =   5475
         _Version        =   65536
         _ExtentX        =   9657
         _ExtentY        =   2249
         _StockProps     =   14
         Caption         =   "Tipos"
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin VB.TextBox TxtCf 
            Height          =   285
            Left            =   1260
            MaxLength       =   7
            TabIndex        =   27
            Top             =   900
            Width           =   791
         End
         Begin VB.TextBox TxtTipopagamento 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1260
            MaxLength       =   3
            TabIndex        =   24
            Top             =   600
            Width           =   500
         End
         Begin VB.TextBox TxtTipoentrada 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1260
            MaxLength       =   3
            TabIndex        =   21
            Top             =   300
            Width           =   500
         End
         Begin VB.Label LblTipoPagamentoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1760
            TabIndex        =   25
            Top             =   600
            Width           =   3650
         End
         Begin VB.Label LblTipoEntradaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1760
            TabIndex        =   22
            Top             =   300
            Width           =   3650
         End
         Begin VB.Label LblCfDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   2100
            TabIndex        =   28
            Top             =   900
            Width           =   3300
         End
         Begin VB.Label LblCf 
            AutoSize        =   -1  'True
            Caption         =   "&Cta Financeira:"
            Height          =   210
            Left            =   120
            TabIndex        =   26
            Top             =   900
            Width           =   1080
         End
         Begin VB.Label LblTipopagamento 
            AutoSize        =   -1  'True
            Caption         =   "&Pagamento :"
            Height          =   210
            Left            =   105
            TabIndex        =   23
            Top             =   600
            Width           =   885
         End
         Begin VB.Label LblTipoentrada 
            AutoSize        =   -1  'True
            Caption         =   "&Entrada :"
            Height          =   210
            Left            =   105
            TabIndex        =   20
            Top             =   300
            Width           =   645
         End
      End
      Begin Threed.SSFrame SSFrame3 
         Height          =   1335
         Left            =   5640
         TabIndex        =   74
         Top             =   3660
         Width           =   5535
         _Version        =   65536
         _ExtentX        =   9763
         _ExtentY        =   2355
         _StockProps     =   14
         Caption         =   "Efetivações"
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin VB.TextBox TxtGemusuario 
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   88
            Top             =   900
            Width           =   1255
         End
         Begin VB.TextBox TxtGemregistro 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3960
            Locked          =   -1  'True
            MaxLength       =   8
            TabIndex        =   90
            Top             =   900
            Width           =   1000
         End
         Begin VB.TextBox TxtOkfinanceiro 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3120
            MaxLength       =   1
            TabIndex        =   84
            Top             =   540
            Width           =   235
         End
         Begin VB.TextBox TxtOkefetivado 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   5070
            MaxLength       =   1
            TabIndex        =   86
            Top             =   540
            Width           =   235
         End
         Begin VB.TextBox TxtOkmarcado 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1000
            MaxLength       =   1
            TabIndex        =   82
            Top             =   540
            Width           =   235
         End
         Begin VB.TextBox TxtOkcontabil 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   5055
            MaxLength       =   1
            TabIndex        =   80
            Top             =   240
            Width           =   235
         End
         Begin VB.TextBox TxtOkdesconto 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3120
            MaxLength       =   1
            TabIndex        =   78
            Top             =   240
            Width           =   235
         End
         Begin VB.TextBox TxtOkboleto 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1000
            MaxLength       =   1
            TabIndex        =   76
            Top             =   240
            Width           =   235
         End
         Begin Threed.SSCommand CmdHistorico 
            Height          =   375
            Left            =   5070
            TabIndex        =   103
            ToolTipText     =   "HISTORÍCO"
            Top             =   870
            Width           =   375
            _Version        =   65536
            _ExtentX        =   661
            _ExtentY        =   661
            _StockProps     =   78
            BevelWidth      =   1
            AutoSize        =   1
            Picture         =   "FrmCapProcessoBaixa.frx":08A4
         End
         Begin VB.Label LblGemusuario 
            AutoSize        =   -1  'True
            Caption         =   "&Gem Usuário :"
            Height          =   210
            Left            =   120
            TabIndex        =   87
            Top             =   900
            Width           =   1020
         End
         Begin VB.Label LblGemregistro 
            AutoSize        =   -1  'True
            Caption         =   "&Gem Registro :"
            Height          =   210
            Left            =   2790
            TabIndex        =   89
            Top             =   960
            Width           =   1065
         End
         Begin VB.Label LblOkfinanceiro 
            AutoSize        =   -1  'True
            Caption         =   "&Financeiro :"
            Height          =   210
            Left            =   2025
            TabIndex        =   83
            Top             =   540
            Width           =   840
         End
         Begin VB.Label LblOkefetivado 
            AutoSize        =   -1  'True
            Caption         =   "&Efet/Conf:"
            Height          =   210
            Left            =   4155
            TabIndex        =   85
            Top             =   540
            Width           =   720
         End
         Begin VB.Label LblOkmarcado 
            AutoSize        =   -1  'True
            Caption         =   "&Marcado :"
            Height          =   210
            Left            =   120
            TabIndex        =   81
            Top             =   540
            Width           =   720
         End
         Begin VB.Label LblOkcontabil 
            AutoSize        =   -1  'True
            Caption         =   "&Contabil :"
            Height          =   210
            Left            =   4155
            TabIndex        =   79
            Top             =   240
            Width           =   660
         End
         Begin VB.Label LblOkdesconto 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "&Desconto :"
            Height          =   210
            Left            =   2025
            TabIndex        =   77
            Top             =   240
            Width           =   780
         End
         Begin VB.Label LblOkboleto 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "&Boleto :"
            Height          =   210
            Left            =   120
            TabIndex        =   75
            Top             =   240
            Width           =   540
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   1545
         Left            =   5640
         TabIndex        =   57
         Top             =   2130
         Width           =   5535
         _Version        =   65536
         _ExtentX        =   9763
         _ExtentY        =   2725
         _StockProps     =   14
         Caption         =   "Pagamento"
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin VB.TextBox TxtPagamentoRecibo 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2970
            MaxLength       =   1
            TabIndex        =   71
            Top             =   1160
            Width           =   235
         End
         Begin VB.TextBox TxtPredatado 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4260
            MaxLength       =   10
            TabIndex        =   73
            Top             =   1160
            Width           =   1140
         End
         Begin VB.TextBox TxtDebconta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1800
            MaxLength       =   1
            TabIndex        =   69
            Top             =   1160
            Width           =   235
         End
         Begin VB.TextBox TxtPagamentovalor 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   600
            MaxLength       =   16
            TabIndex        =   67
            Top             =   850
            Width           =   1770
         End
         Begin VB.TextBox TxtPagamentobanco 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1080
            MaxLength       =   3
            TabIndex        =   64
            Top             =   540
            Width           =   500
         End
         Begin VB.TextBox TxtPagamentodocumento 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1080
            MaxLength       =   6
            TabIndex        =   59
            Top             =   240
            Width           =   975
         End
         Begin VB.TextBox TxtPagamentoespecie 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2070
            MaxLength       =   2
            TabIndex        =   60
            Top             =   240
            Width           =   450
         End
         Begin VB.TextBox TxtPagamentodata 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4260
            MaxLength       =   10
            TabIndex        =   62
            Top             =   240
            Width           =   1140
         End
         Begin VB.Label LblCancelado 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            Caption         =   "CANCELADO"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   165
            Left            =   2640
            TabIndex        =   115
            Top             =   210
            Width           =   1095
         End
         Begin VB.Label TxtCancelado 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   165
            Left            =   2640
            TabIndex        =   114
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Recibo :"
            Height          =   210
            Left            =   2280
            TabIndex        =   70
            Top             =   1155
            Width           =   585
         End
         Begin VB.Label LblVrDif 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FF8080&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000005&
            Height          =   285
            Left            =   3660
            TabIndex        =   101
            Top             =   850
            Width           =   1755
         End
         Begin VB.Label LblDif 
            AutoSize        =   -1  'True
            Caption         =   "Diferença:"
            ForeColor       =   &H00C00000&
            Height          =   210
            Left            =   2640
            TabIndex        =   100
            Top             =   855
            Width           =   750
         End
         Begin VB.Label LblPredatado 
            AutoSize        =   -1  'True
            Caption         =   "&Predatado:"
            Height          =   210
            Left            =   3450
            TabIndex        =   72
            Top             =   1155
            Width           =   780
         End
         Begin VB.Label LblDebconta 
            AutoSize        =   -1  'True
            Caption         =   "&Débito em C/Corrente :"
            Height          =   210
            Left            =   90
            TabIndex        =   68
            Top             =   1155
            Width           =   1620
         End
         Begin VB.Label LblPagamentovalor 
            AutoSize        =   -1  'True
            Caption         =   "&Valor :"
            Height          =   210
            Left            =   120
            TabIndex        =   66
            Top             =   855
            Width           =   480
         End
         Begin VB.Label LblPagamentobancoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1600
            TabIndex        =   65
            Top             =   540
            Width           =   3815
         End
         Begin VB.Label LblPagamentobanco 
            AutoSize        =   -1  'True
            Caption         =   "&Banco :"
            Height          =   210
            Left            =   120
            TabIndex        =   63
            Top             =   600
            Width           =   555
         End
         Begin VB.Label LblPagamentodocumento 
            AutoSize        =   -1  'True
            Caption         =   "&Documento :"
            Height          =   210
            Left            =   120
            TabIndex        =   58
            Top             =   300
            Width           =   900
         End
         Begin VB.Label LblPagamentodata 
            AutoSize        =   -1  'True
            Caption         =   "&Data :"
            Height          =   210
            Left            =   3780
            TabIndex        =   61
            Top             =   270
            Width           =   420
         End
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   92
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCapProcessoBaixa.frx":0BBE
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   93
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCapProcessoBaixa.frx":1310
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   94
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
         TabIndex        =   95
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCapProcessoBaixa.frx":1A62
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   96
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCapProcessoBaixa.frx":21B4
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   97
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCapProcessoBaixa.frx":2906
      End
      Begin VB.OptionButton OptProcesso 
         Caption         =   "Processo"
         Height          =   195
         Left            =   5535
         TabIndex        =   98
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptFornecedor 
         Caption         =   "Fornecedor"
         Height          =   195
         Left            =   7360
         TabIndex        =   99
         Top             =   5220
         Width           =   1725
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   120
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
         Left            =   10590
         Top             =   5340
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   11
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":2EA0
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":31BC
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":34D8
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":37F4
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":40D0
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":43EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":4840
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":4C94
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":4FB0
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":52CA
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCapProcessoBaixa.frx":5BA6
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSFrame SSFrame7 
         Height          =   1935
         Left            =   5640
         TabIndex        =   51
         Top             =   120
         Width           =   5535
         _Version        =   65536
         _ExtentX        =   9763
         _ExtentY        =   3413
         _StockProps     =   14
         Caption         =   "Observações"
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin VB.TextBox TxtObservacao 
            Height          =   705
            Left            =   120
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   52
            Top             =   300
            Width           =   5355
         End
         Begin VB.TextBox TxtBarra 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   120
            MaxLength       =   47
            TabIndex        =   54
            Top             =   1260
            Width           =   5310
         End
         Begin VB.TextBox TxtBarraLote 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4440
            MaxLength       =   6
            TabIndex        =   56
            Top             =   1590
            Width           =   1000
         End
         Begin VB.Label LblBarra 
            AutoSize        =   -1  'True
            Caption         =   "&Barra :"
            Height          =   210
            Left            =   120
            TabIndex        =   53
            Top             =   1020
            Width           =   495
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&Lote :"
            Height          =   210
            Left            =   120
            TabIndex        =   55
            Top             =   1650
            Width           =   405
         End
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   1335
         Left            =   60
         TabIndex        =   29
         Top             =   2760
         Width           =   5475
         _Version        =   65536
         _ExtentX        =   9657
         _ExtentY        =   2355
         _StockProps     =   14
         Caption         =   "Valores"
         ForeColor       =   192
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin Threed.SSFrame FraJuros 
            Height          =   1095
            Left            =   2790
            TabIndex        =   104
            Top             =   1080
            Width           =   2565
            _Version        =   65536
            _ExtentX        =   4524
            _ExtentY        =   1940
            _StockProps     =   14
            Caption         =   "Tipos de Juros"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Alignment       =   2
            Begin VB.ListBox ListaJuros 
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   480
               Left            =   60
               Sorted          =   -1  'True
               TabIndex        =   107
               Top             =   210
               Width           =   2475
            End
            Begin VB.TextBox TxtTipoJuros 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   60
               MaxLength       =   3
               TabIndex        =   106
               Top             =   720
               Width           =   500
            End
            Begin VB.TextBox TxtTipoJurosVr 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   870
               TabIndex        =   105
               Top             =   720
               Width           =   1650
            End
            Begin VB.Label Label5 
               Caption         =   "Vr:"
               Height          =   255
               Left            =   650
               TabIndex        =   108
               Top             =   720
               Width           =   225
            End
         End
         Begin Threed.SSFrame FraDesconto 
            Height          =   1095
            Left            =   90
            TabIndex        =   109
            Top             =   1110
            Width           =   2565
            _Version        =   65536
            _ExtentX        =   4524
            _ExtentY        =   1940
            _StockProps     =   14
            Caption         =   "Tipos de Descontos"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Alignment       =   2
            Begin VB.TextBox TxtTipoDescontoVr 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   870
               TabIndex        =   112
               Top             =   720
               Width           =   1650
            End
            Begin VB.TextBox TxtTipoDesconto 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   60
               MaxLength       =   3
               TabIndex        =   111
               Top             =   720
               Width           =   500
            End
            Begin VB.ListBox ListaDesconto 
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   480
               Left            =   60
               Sorted          =   -1  'True
               TabIndex        =   110
               Top             =   210
               Width           =   2475
            End
            Begin VB.Label Label13 
               Caption         =   "Vr:"
               Height          =   255
               Left            =   650
               TabIndex        =   113
               Top             =   720
               Width           =   225
            End
         End
         Begin VB.TextBox TxtMoeda 
            Height          =   285
            Left            =   4890
            MaxLength       =   2
            TabIndex        =   37
            Top             =   300
            Width           =   470
         End
         Begin VB.TextBox TxtVlrdocumento 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1000
            MaxLength       =   16
            TabIndex        =   31
            Top             =   300
            Width           =   1650
         End
         Begin VB.TextBox TxtVlrprocesso 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1000
            MaxLength       =   16
            TabIndex        =   33
            Top             =   600
            Width           =   1650
         End
         Begin VB.TextBox TxtVlrdesconto 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1000
            Locked          =   -1  'True
            MaxLength       =   16
            TabIndex        =   35
            ToolTipText     =   "Duplo Click para detalhar descontos"
            Top             =   900
            Width           =   1650
         End
         Begin VB.TextBox TxtDatadesconto 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4170
            MaxLength       =   10
            TabIndex        =   41
            Top             =   900
            Width           =   1200
         End
         Begin VB.TextBox TxtVlrJuros 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   3735
            MaxLength       =   16
            TabIndex        =   39
            Top             =   600
            Width           =   1650
         End
         Begin VB.Label LblMoeda 
            AutoSize        =   -1  'True
            Caption         =   "&Moeda :"
            Height          =   210
            Left            =   3060
            TabIndex        =   36
            Top             =   300
            Width           =   570
         End
         Begin VB.Label LblVlrdocumento 
            AutoSize        =   -1  'True
            Caption         =   "&Documento :"
            Height          =   210
            Left            =   120
            TabIndex        =   30
            Top             =   300
            Width           =   900
         End
         Begin VB.Label LblVlrprocesso 
            AutoSize        =   -1  'True
            Caption         =   "&Processo :"
            Height          =   210
            Left            =   120
            TabIndex        =   32
            Top             =   600
            Width           =   780
         End
         Begin VB.Label LblVlrdesconto 
            AutoSize        =   -1  'True
            Caption         =   "&Desconto :"
            Height          =   210
            Left            =   120
            TabIndex        =   34
            Top             =   900
            Width           =   780
         End
         Begin VB.Label LblDatadesconto 
            AutoSize        =   -1  'True
            Caption         =   "&Data Desconto:"
            Height          =   210
            Left            =   3030
            TabIndex        =   40
            Top             =   900
            Width           =   1110
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "&Juros :"
            Height          =   210
            Left            =   3060
            TabIndex        =   38
            Top             =   600
            Width           =   495
         End
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   102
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
         NumButtons      =   7
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdLeitor"
            Object.ToolTipText     =   "Baixa pelo Leitor"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdLeitorAlt"
            Object.ToolTipText     =   "Baixa pelo Leitor com Alteração"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGridBI"
            Object.ToolTipText     =   "Consulta de Apoio"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCapProcessoBaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblCapProcesso As Recordset
Dim TblCapProcessoAux As Recordset
Dim Processo As String
Dim JaBaixadoOk As Boolean
Dim Relatorio As String
Dim Autorizado As String
Dim Disponivel As Boolean
Dim CodVinc As String
Private Sub Form_Load()
    ServerOk = "OK"
    '****************************************************************************************************************************
    SQL = "SELECT Table_Name FROM Dba_Tables WHERE  Table_Name= " + AspTip + UCase("CapProcessoDisp") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Disponivel = True: If TblCons.EOF Then Disponivel = False
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    FraDesconto.Left = 2880
    FraDesconto.Top = 190
    FraDesconto.Visible = False
    FraJuros.Left = 2880
    FraJuros.Top = 190
    FraJuros.Visible = False
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Processo a Pagar"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Processo a Pagar"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + AspTip + "CAPPROCESSOBAIXA" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Dim Botao(20)
        Botao(1) = "Baixa e Alteração Pagamento"
        Botao(2) = "Baixa por Leitor"
        Botao(3) = "Leitor e Alteração Geral"
        Botao(4) = "Consulta de Apoio"
        For A = 1 To 4
            SQL = "INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + AspTip + "CAPPROCESSOBAIXA" + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + AspTip + MascRet + AspTip + ", " + Chr(13)
            SQL = SQL + AspTip + Botao(A) + AspTip + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + AspTip + Left("XXXX" + Space(20), 20) + AspTip
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + "CAPPROCESSOBAIXA" + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + "CAPPROCESSOBAIXA" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + AspTip + UsuarioOracle + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Mid(TblCons("BotaoAcesso"), 1, 1) <> "X" Then TlbOpcoes.Buttons(1).Visible = False
    If Mid(TblCons("BotaoAcesso"), 2, 1) <> "X" Then TlbOpcoes.Buttons(2).Visible = False
    If Mid(TblCons("BotaoAcesso"), 3, 1) <> "X" Then TlbOpcoes.Buttons(3).Visible = False
    If Mid(TblCons("BotaoAcesso"), 4, 1) <> "X" Then TlbOpcoes.Buttons(5).Visible = False
    '****************************************************************************************************************************
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptProcesso.Visible = False
    OptFornecedor.Visible = False
    Limpa_Campos
    Desativa_Campos
    FraDesconto.Visible = False
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    Ativa_Campos
    FraDesconto.Visible = False
End Sub
Private Sub Ativa_Campos()
    TxtProcesso.Enabled = True
    If Opcao = "G" Then
        TxtFornecedor.Enabled = True
        TxtEmissao.Enabled = True
        TxtDocumento.Enabled = True
        TxtEspecie.Enabled = True
        TxtBanco.Enabled = True
        TxtDuplicata.Enabled = True
        TxtEntrada.Enabled = True
        TxtVencimento.Enabled = True
        TxtProgramacao.Enabled = True
        TxtCf.Enabled = True
        TxtEmpresa.Enabled = True
        TxtOrigem.Enabled = True
        TxtMoeda.Enabled = True
        'TxtVlrdocumento.Enabled = True
        'TxtVlrprocesso.Enabled = True
        TxtVlrJuros.Enabled = True
        TxtVlrdesconto.Enabled = True
        TxtDatadesconto.Enabled = True
        TxtObservacao.Enabled = True
        TxtTipoEntrada.Enabled = True
        TxtTipoPagamento.Enabled = True
    End If
    If Trim(TxtOkEfetivado) <> "X" Then
        TxtPagamentodata.Enabled = True
        TxtPagamentoespecie.Enabled = True
        TxtPagamentodocumento.Enabled = True
        TxtPagamentobanco.Enabled = True
        TxtPagamentovalor.Enabled = True
        TxtDebconta.Enabled = True
        TxtPagamentoRecibo.Enabled = True
        TxtPreDatado.Enabled = True
    End If
    'TxtOkboleto.Enabled = True
    'TxtOkDesconto.Enabled = True
    'TxtOkcontabil.Enabled = True
    'TxtOkMarcado.Enabled = True
    'TxtOkefetivado.Enabled = True
    'TxtOkfinanceiro.Enabled = True
    'TxtBarra.Enabled = True
    'TxtBarraLote.Enabled = True
    'TxtGemusuario.Enabled = True
    'TxtGemregistro.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtProcesso.Enabled = False
    TxtFornecedor.Enabled = False
    TxtEmissao.Enabled = False
    TxtDocumento.Enabled = False
    TxtEspecie.Enabled = False
    TxtBanco.Enabled = False
    TxtDuplicata.Enabled = False
    TxtEntrada.Enabled = False
    TxtVencimento.Enabled = False
    TxtProgramacao.Enabled = False
    TxtCf.Enabled = False
    TxtEmpresa.Enabled = False
    TxtOrigem.Enabled = False
    TxtMoeda.Enabled = False
    TxtVlrdocumento.Enabled = False
    TxtVlrprocesso.Enabled = False
    TxtVlrJuros.Enabled = False
    TxtVlrdesconto.Enabled = False
    TxtDatadesconto.Enabled = False
    TxtPagamentodata.Enabled = False
    TxtPagamentoespecie.Enabled = False
    TxtPagamentodocumento.Enabled = False
    TxtPagamentobanco.Enabled = False
    TxtPagamentovalor.Enabled = False
    TxtObservacao.Enabled = False
    TxtDebconta.Enabled = False
    TxtPagamentoRecibo.Enabled = False
    TxtPreDatado.Enabled = False
    TxtTipoEntrada.Enabled = False
    TxtTipoPagamento.Enabled = False
    TxtOkboleto.Enabled = False
    TxtOkdesconto.Enabled = False
    TxtOkcontabil.Enabled = False
    TxtOkmarcado.Enabled = False
    TxtOkEfetivado.Enabled = False
    TxtOkfinanceiro.Enabled = False
    TxtBarra.Enabled = False
    TxtBarraLote.Enabled = False
    TxtGemusuario.Enabled = False
    TxtGemregistro.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    JaBaixadoOk = False
    SQL = "SELECT * FROM CapProcesso WHERE Processo = " + AspTip + TblCapProcesso("Processo") + AspTip
    Set TblCapProcessoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCapProcessoAux("Processo"))) Then TxtProcesso = TblCapProcessoAux("Processo") Else TxtProcesso = ""
    If Not (IsNull(TblCapProcessoAux("Fornecedor"))) Then TxtFornecedor = TblCapProcessoAux("Fornecedor") Else TxtFornecedor = ""
    If Not (IsNull(TblCapProcessoAux("Emissao"))) Then MascTip = "##/##/####": MascCpo = TblCapProcessoAux("Emissao"): Mascara: TxtEmissao = MascRet Else TxtEmissao = ""
    If Not (IsNull(TblCapProcessoAux("Documento"))) Then TxtDocumento = TblCapProcessoAux("Documento") Else TxtDocumento = ""
    If Not (IsNull(TblCapProcessoAux("Especie"))) Then TxtEspecie = TblCapProcessoAux("Especie") Else TxtEspecie = ""
    If Not (IsNull(TblCapProcessoAux("Banco"))) Then TxtBanco = TblCapProcessoAux("Banco") Else TxtBanco = ""
    If Not (IsNull(TblCapProcessoAux("Duplicata"))) Then TxtDuplicata = TblCapProcessoAux("Duplicata") Else TxtDuplicata = ""
    If Not (IsNull(TblCapProcessoAux("Entrada"))) Then MascTip = "##/##/####": MascCpo = TblCapProcessoAux("Entrada"): Mascara: TxtEntrada = MascRet Else TxtEntrada = ""
    If Not (IsNull(TblCapProcessoAux("Vencimento"))) Then MascTip = "##/##/####": MascCpo = TblCapProcessoAux("Vencimento"): Mascara: TxtVencimento = MascRet Else TxtVencimento = ""
    If Not (IsNull(TblCapProcessoAux("Programacao"))) Then MascTip = "##/##/####": MascCpo = TblCapProcessoAux("Programacao"): Mascara: TxtProgramacao = MascRet Else TxtProgramacao = ""
    If Not (IsNull(TblCapProcessoAux("Cf"))) Then TxtCf = TblCapProcessoAux("Cf") Else TxtCf = ""
    If Not (IsNull(TblCapProcessoAux("Empresa"))) Then TxtEmpresa = TblCapProcessoAux("Empresa") Else TxtEmpresa = ""
    If Not (IsNull(TblCapProcessoAux("Origem"))) Then TxtOrigem = TblCapProcessoAux("Origem") Else TxtOrigem = ""
    If Not (IsNull(TblCapProcessoAux("Moeda"))) Then TxtMoeda = TblCapProcessoAux("Moeda") Else TxtMoeda = ""
    If Not (IsNull(TblCapProcessoAux("Vlrdocumento"))) Then MascTip = "999999999999#,##": MascCpo = TblCapProcessoAux("Vlrdocumento"): Mascara: TxtVlrdocumento = MascRet
    If Not (IsNull(TblCapProcessoAux("Vlrprocesso"))) Then MascTip = "999999999999#,##": MascCpo = TblCapProcessoAux("Vlrprocesso"): Mascara: TxtVlrprocesso = MascRet
    If Not (IsNull(TblCapProcessoAux("VlrJuros"))) Then MascTip = "999999999999#,##": MascCpo = TblCapProcessoAux("VlrJuros"): Mascara: TxtVlrJuros = MascRet
    If Not (IsNull(TblCapProcessoAux("VlrDesconto"))) Then MascTip = "999999999999#,##": MascCpo = TblCapProcessoAux("VlrDesconto"): Mascara: TxtVlrdesconto = MascRet
    If Not (IsNull(TblCapProcessoAux("DataDesconto"))) Then TxtDatadesconto = TblCapProcessoAux("DataDesconto") Else TxtDatadesconto = ""
    If Not (IsNull(TblCapProcessoAux("Observacao"))) Then TxtObservacao = TblCapProcessoAux("Observacao") Else TxtObservacao = ""
    If Opcao <> "L" Or JaBaixadoOk = True Then
        If Not (IsNull(TblCapProcessoAux("Pagamentodata"))) Then MascTip = "##/##/####": MascCpo = TblCapProcessoAux("PagamentoData"): Mascara: TxtPagamentodata = MascRet Else TxtPagamentodata = ""
        If Not (IsNull(TblCapProcessoAux("Pagamentoespecie"))) Then TxtPagamentoespecie = TblCapProcessoAux("Pagamentoespecie") Else TxtPagamentoespecie = ""
        If Not (IsNull(TblCapProcessoAux("Pagamentodocumento"))) Then TxtPagamentodocumento = TblCapProcessoAux("Pagamentodocumento") Else TxtPagamentodocumento = ""
        If Not (IsNull(TblCapProcessoAux("PagamentoBanco"))) Then TxtPagamentobanco = TblCapProcessoAux("PagamentoBanco") Else TxtPagamentobanco = ""
        If Not (IsNull(TblCapProcessoAux("Debconta"))) Then TxtDebconta = TblCapProcessoAux("Debconta") Else TxtDebconta = ""
        If Not (IsNull(TblCapProcessoAux("PagamentoRecibo"))) Then TxtPagamentoRecibo = TblCapProcessoAux("PagamentoRecibo") Else TxtPagamentoRecibo = ""
        If Not (IsNull(TblCapProcessoAux("Predatado"))) Then MascTip = "##/##/####": MascCpo = TblCapProcessoAux("Predatado"): Mascara: TxtPreDatado = MascRet Else TxtPreDatado = ""
        If Not (IsNull(TblCapProcessoAux("PagamentoValor"))) Then MascTip = "999999999999#,##": MascCpo = TblCapProcessoAux("PagamentoValor"): Mascara: TxtPagamentovalor = MascRet
    End If
    If Not (IsNull(TblCapProcessoAux("TipoEntrada"))) Then TxtTipoEntrada = TblCapProcessoAux("TipoEntrada") Else TxtTipoEntrada = ""
    If Not (IsNull(TblCapProcessoAux("Tipopagamento"))) Then TxtTipoPagamento = TblCapProcessoAux("Tipopagamento") Else TxtTipoPagamento = ""
    If Not (IsNull(TblCapProcessoAux("Okboleto"))) Then TxtOkboleto = TblCapProcessoAux("Okboleto") Else TxtOkboleto = ""
    If Not (IsNull(TblCapProcessoAux("OkDesconto"))) Then TxtOkdesconto = TblCapProcessoAux("OkDesconto") Else TxtOkdesconto = ""
    If Not (IsNull(TblCapProcessoAux("Okcontabil"))) Then TxtOkcontabil = TblCapProcessoAux("Okcontabil") Else TxtOkcontabil = ""
    If Not (IsNull(TblCapProcessoAux("OkMarcado"))) Then TxtOkmarcado = TblCapProcessoAux("OkMarcado") Else TxtOkmarcado = ""
    If Not (IsNull(TblCapProcessoAux("Okefetivado"))) Then TxtOkEfetivado = TblCapProcessoAux("Okefetivado") Else TxtOkEfetivado = ""
    If Not (IsNull(TblCapProcessoAux("Okfinanceiro"))) Then TxtOkfinanceiro = TblCapProcessoAux("Okfinanceiro") Else TxtOkfinanceiro = ""
    If Not (IsNull(TblCapProcessoAux("Barra"))) Then TxtBarra = TblCapProcessoAux("Barra") Else TxtBarra = ""
    If Not (IsNull(TblCapProcessoAux("BarraLote"))) Then TxtBarraLote = TblCapProcessoAux("BarraLote") Else TxtBarraLote = ""
    If Not (IsNull(TblCapProcessoAux("Gemusuario"))) Then TxtGemusuario = TblCapProcessoAux("Gemusuario") Else TxtGemusuario = ""
    If Not (IsNull(TblCapProcessoAux("Gemregistro"))) Then TxtGemregistro = TblCapProcessoAux("Gemregistro") Else TxtGemregistro = ""
    If Not (IsNull(TblCapProcessoAux("Relatorio"))) Then Relatorio = TblCapProcessoAux("Relatorio") Else Relatorio = ""
    If Not (IsNull(TblCapProcessoAux("Autorizado"))) Then Autorizado = TblCapProcessoAux("Autorizado") Else Autorizado = ""
    If Not (IsNull(TblCapProcessoAux("Cancelamento"))) Then TxtCancelado = TblCapProcessoAux("CANCELAMENTO") Else TxtCancelado = ""
    '****************************************************************************************************************************
    If TxtCancelado = "" Then
       LblCancelado.Visible = False
       TxtCancelado.Visible = False
    Else
       LblCancelado.Visible = True
       TxtCancelado.Visible = True
    End If
    '****************************************************************************************************************************
    If Val(TxtPagamentodocumento) = 0 And TxtCancelado = "" Then
        LblVrDif = ""
        TxtPagamentodata = ""
        TxtPagamentoespecie = ""
        TxtPagamentodocumento = ""
        TxtPagamentobanco = ""
        TxtPagamentovalor = ""
        TxtDebconta = ""
        TxtPagamentoRecibo = ""
        TxtPreDatado = ""
        LblPagamentobancoDescricao.Caption = ""
        'PC 12/11/03
        'Relatorio = ""
        'Autorizado = ""
    End If
    DescricaoFornecedor
    DescricaoBanco
    DescricaoCF
    DescricaoMoeda
    DescricaoPagamentoBanco
    DescricaoTipoEntrada
    DescricaoTipopagamento
    Processo = TxtProcesso
    Diferenca
    FraDesconto.Visible = False
End Sub
Private Sub Gravar_Tabela()
   '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Processo": CpoTxt(NCpo) = TxtProcesso: CpoMas(NCpo) = "######-##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fornecedor": CpoTxt(NCpo) = TxtFornecedor: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Emissao": CpoTxt(NCpo) = TxtEmissao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = TxtDocumento: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "Especie": CpoTxt(NCpo) = TxtEspecie: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = TxtBanco: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Duplicata": CpoTxt(NCpo) = TxtDuplicata: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Entrada": CpoTxt(NCpo) = TxtEntrada: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vencimento": CpoTxt(NCpo) = TxtVencimento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Programacao": CpoTxt(NCpo) = TxtProgramacao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = TxtCf: CpoMas(NCpo) = "#######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Origem": CpoTxt(NCpo) = TxtOrigem: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Moeda": CpoTxt(NCpo) = TxtMoeda: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vlrdocumento": CpoTxt(NCpo) = TxtVlrdocumento: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vlrprocesso": CpoTxt(NCpo) = TxtVlrprocesso: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrDesconto": CpoTxt(NCpo) = TxtVlrdesconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataDesconto": CpoTxt(NCpo) = TxtDatadesconto: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagamentodata": CpoTxt(NCpo) = TxtPagamentodata: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagamentoespecie": CpoTxt(NCpo) = TxtPagamentoespecie: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagamentodocumento": CpoTxt(NCpo) = TxtPagamentodocumento: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "PagamentoBanco": CpoTxt(NCpo) = TxtPagamentobanco: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagamentovalor": CpoTxt(NCpo) = TxtPagamentovalor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "Debconta": CpoTxt(NCpo) = TxtDebconta: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Predatado": CpoTxt(NCpo) = TxtPreDatado: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TxtTipoEntrada: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tipopagamento": CpoTxt(NCpo) = TxtTipoPagamento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Okboleto": CpoTxt(NCpo) = TxtOkboleto: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "OkDesconto": CpoTxt(NCpo) = TxtOkdesconto: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Okcontabil": CpoTxt(NCpo) = TxtOkcontabil: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Okmarcado": CpoTxt(NCpo) = TxtOkmarcado: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Okefetivado": CpoTxt(NCpo) = TxtOkEfetivado: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Okfinanceiro": CpoTxt(NCpo) = TxtOkfinanceiro: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Barra": CpoTxt(NCpo) = TxtBarra: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "BarraLote": CpoTxt(NCpo) = TxtBarraLote: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Gemusuario": CpoTxt(NCpo) = TxtGemusuario: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Gemregistro": CpoTxt(NCpo) = TxtGemregistro: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "Relatorio": CpoTxt(NCpo) = Relatorio: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "Autorizado": CpoTxt(NCpo) = Autorizado: CpoMas(NCpo) = "A30"
    CodProcesso = Replace(TxtProcesso, "'", "")
    CodProcesso = Replace(CodProcesso, "-", "")
    NCpo = NCpo + 1: Cpo(NCpo) = "Codbarra": CpoTxt(NCpo) = SqlChr(InserirBarra(CStr(CodProcesso))): CpoMas(NCpo) = "ESPECIAL"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagamentoextenso": CpoTxt(NCpo) = TxtPagamentoextenso: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagamentorecibo": CpoTxt(NCpo) = TxtPagamentoRecibo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagamentofavorecido": CpoTxt(NCpo) = TxtPagamentofavorecido: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pagamentovrcheque": CpoTxt(NCpo) = TxtPagamentovrcheque: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrJuros": CpoTxt(NCpo) = TxtVlrJuros: CpoMas(NCpo) = "999999999999#.##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM CapProcesso WHERE Processo = " + MSqlStr(TxtProcesso)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Disponivel = False Then
                SQL = "SELECT Max(CapProcesso.Processo) AS Processo FROM CapProcesso"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                UltProcesso = TblCons("Processo")
                Set TblCons = Nothing
                TxtProcesso = CStr((Val(Left(UltProcesso, 6) + 1) * 100) + 1)
            Else
                '****************************************************************************************************************
                Arquivo.BeginTrans
                '****************************************************************************************************************
                SQL = "SELECT Min(Disponivel) AS Processo FROM CapProcessoDisp"
                Set TblConsDisp = AbreTabela.SqlSELECT(SQL)
                TxtProcesso = TblConsDisp(0)
                Set TblConsDisp = Nothing
                '****************************************************************************************************************
                SQL = "DELETE CapProcessoDisp WHERE Disponivel = " + MSqlStr(TxtProcesso)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                Arquivo.CommitTrans
                '****************************************************************************************************************
            End If
            TxtProcesso = CStr((Val(Left(TxtProcesso, 6) + 1) * 100) + 1)
            MascTip = "######-##": MascCpo = TxtProcesso: Mascara: TxtProcesso = MascRet
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO CapProcesso(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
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
        SQL = SQL + " , " + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CapProcesso SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + MascRet + AspTip
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + Trim(CpoTxt(A)) + AspTip
                End If
                If Left(CpoMas(A), 1) = "E" Then
                    CpoDad = Trim(CpoTxt(A))
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                End If
                If A <> NCpo Then
                    SQL = SQL + Cpo(A) + " = " + CpoDad + " ," + Chr(13)
                Else
                    SQL = SQL + Cpo(A) + " = " + CpoDad
                End If
            Else
                If A <> NCpo Then
                    SQL = SQL + Cpo(A) + " = NULL , " + Chr(13)
                Else
                    SQL = SQL + Cpo(A) + " = NULL"
                End If
            End If
        Next A
        SQL = SQL + " , " + Chr(13)
        SQL = SQL + "UltimaAlteracao = "
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql
        SQL = SQL + Chr(13) + "WHERE Processo=" + AspTip + Processo + AspTip
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
    Exit Sub
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
 LblCancelado.Visible = False
    TxtCancelado.Visible = False
 
    JaBaixadoOk = False
    ListaDesconto.Clear
    TxtTipoDesconto = ""
    TxtTipoDescontoVr = ""
    LblVrDif = ""
    TxtProcesso = ""
    TxtFornecedor = ""
    TxtEmissao = ""
    TxtDocumento = ""
    TxtEspecie = ""
    TxtBanco = ""
    TxtDuplicata = ""
    TxtEntrada = ""
    TxtVencimento = ""
    TxtProgramacao = ""
    TxtCf = ""
    TxtEmpresa = ""
    TxtOrigem = ""
    TxtMoeda = ""
    TxtVlrdocumento = ""
    TxtVlrprocesso = ""
    TxtVlrJuros = ""
    TxtVlrdesconto = ""
    TxtDatadesconto = ""
    If Opcao <> "L" Then
        TxtPagamentodata = ""
        TxtPagamentoespecie = ""
        TxtPagamentodocumento = ""
        TxtPagamentobanco = ""
        TxtObservacao = ""
        TxtDebconta = ""
        TxtPagamentoRecibo = ""
        TxtPreDatado = ""
        LblPagamentobancoDescricao.Caption = ""
    End If
    TxtPagamentovalor = ""
    TxtTipoEntrada = ""
    TxtTipoPagamento = ""
    TxtOkboleto = ""
    TxtOkdesconto = ""
    TxtOkcontabil = ""
    TxtOkmarcado = ""
    TxtOkEfetivado = ""
    TxtOkfinanceiro = ""
    TxtBarra = ""
    TxtBarraLote = ""
    TxtGemusuario = ""
    TxtGemregistro = ""
    LblFornecedorDescricao.Caption = ""
    Timer1.Enabled = False
    LblFornecedorDescricao.BackColor = &H80000005: LblFornecedorDescricao.ForeColor = &H80000008
    FraDevedor.Visible = False
    LblBancoDescricao.Caption = ""
    LblCfDescricao.Caption = ""
    LblTipoEntradaDescricao.Caption = ""
    LblTipoPagamentoDescricao.Caption = ""
    FocoPoint = False
    TxtProcesso.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
     '--------------------------------------------------------------------------------
    SQL = "SELECT Registro FROM FinMovimento "
    SQL = SQL + " WHERE Documento = " + MSqlStr(TxtPagamentodocumento + "-" + TxtPagamentoespecie)
    SQL = SQL + " AND Data = " + MSqlDat(TxtPagamentodata)
    SQL = SQL + " AND Banco = " + MSqlStr(TxtPagamentobanco)
    Set TblConsFin = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsFin.EOF) Then
        MsgBox "Já Existe este Documento no Financeiro" + Chr(13) + Chr(13) + "               Registro : " + TblConsFin("Registro") + Chr(13) + Chr(13) + "Impossível Baixar com o Mesmo Numero nesta Data", vbCritical, "Atenção ..."
        TxtPagamentodocumento.SetFocus
        Exit Sub
    End If
    '--------------------------------------------------------------------------------
    If TxtProcesso = "" Then TxtProcesso.SetFocus: Exit Sub
    If TxtFornecedor = "" Then TxtFornecedor.SetFocus: Exit Sub
    If TxtEmissao = "" Then TxtEmissao.SetFocus: Exit Sub
    'If TxtDocumento = "" Then TxtDocumento.SetFocus: Exit Sub
    If TxtEspecie = "" Then TxtEspecie.SetFocus: Exit Sub
    If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
    'If TxtDuplicata = "" Then TxtDuplicata.SetFocus: Exit Sub
    If TxtEntrada = "" Then TxtEntrada.SetFocus: Exit Sub
    If TxtVencimento = "" Then TxtVencimento.SetFocus: Exit Sub
    If TxtProgramacao = "" Then TxtProgramacao.SetFocus: Exit Sub
    If TxtCf = "" Then TxtCf.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtOrigem = "" Then TxtOrigem.SetFocus: Exit Sub
    If TxtMoeda = "" Then TxtMoeda.SetFocus: Exit Sub
    If TxtVlrdocumento = "" Then TxtVlrdocumento.SetFocus: Exit Sub
    If TxtVlrprocesso = "" Then TxtVlrprocesso.SetFocus: Exit Sub
    'If TxtVlrJuros = "" Then TxtVlrJuros.SetFocus: Exit Sub
    'If TxtVlrDesconto = "" Then TxtVlrDesconto.SetFocus: Exit Sub
    'If TxtDataDesconto = "" Then TxtDataDesconto.SetFocus: Exit Sub
    'If TxtPagamentodata = "" Then TxtPagamentodata.SetFocus: Exit Sub
    'If TxtPagamentoespecie = "" Then TxtPagamentoespecie.SetFocus: Exit Sub
    'If TxtPagamentodocumento = "" Then TxtPagamentodocumento.SetFocus: Exit Sub
    'If TxtPagamentoBanco = "" Then TxtPagamentoBanco.SetFocus: Exit Sub
    'If TxtPagamentovalor = "" Then TxtPagamentovalor.SetFocus: Exit Sub
    'If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    'If TxtDebconta = "" Then TxtDebconta.SetFocus: Exit Sub
    'If TxtPagamentoRecibo = "" Then TxtPagamentoRecibo.SetFocus: Exit Sub
    'If TxtPredatado = "" Then TxtPredatado.SetFocus: Exit Sub
    If TxtTipoEntrada = "" Then TxtTipoEntrada.SetFocus: Exit Sub
    If TxtTipoPagamento = "" Then TxtTipoPagamento.SetFocus: Exit Sub
    'If TxtOkboleto = "" Then TxtOkboleto.SetFocus: Exit Sub
    'If TxtOkDesconto = "" Then TxtOkDesconto.SetFocus: Exit Sub
    'If TxtOkcontabil = "" Then TxtOkcontabil.SetFocus: Exit Sub
    'If TxtOkMarcado = "" Then TxtOkMarcado.SetFocus: Exit Sub
    'If TxtOkefetivado = "" Then TxtOkefetivado.SetFocus: Exit Sub
    'If TxtOkfinanceiro = "" Then TxtOkfinanceiro.SetFocus: Exit Sub
    'If TxtBarra = "" Then TxtBarra.SetFocus: Exit Sub
    'If TxtBarraLote = "" Then TxtBarraLote.SetFocus: Exit Sub
    'If TxtGemusuario = "" Then TxtGemusuario.SetFocus: Exit Sub
    'If TxtGemregistro = "" Then TxtGemregistro.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar/Baixar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtProcesso.SetFocus
    End If
    If Button.Key = "CmdLeitor" Then
        Opcao = "L"
        Desativa_Botao
        Gravar.Caption = "&Baixar Leitor"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtProcesso.SetFocus
    End If
    If Button.Key = "CmdLeitorAlt" Then
        Opcao = "G"
        Desativa_Botao
        Gravar.Caption = "&Baixa Leitor e Altera"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtProcesso.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtProcesso.SetFocus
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
        OptProcesso.Visible = True
        OptFornecedor.Visible = True
        Navega.Visible = True
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = "SELECT Processo FROM CapProcesso   WHERE Empresa = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Pagar")) + " ORDER BY Processo"
        Set TblCapProcesso = AbreTabela.SqlSELECT(SQL)
        TblCapProcesso.MoveFirst
        Screen.MousePointer = 0
        SQL = "SELECT Count(*) FROM CapProcesso"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Pagar"))

        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCons(0)
        If Navega.Max = 0 Then Navega.Max = 1
        Set TblCons = Nothing
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoSistema + "CapProcesso.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de Processo a Pagar"
        Imprimir.SelectionFormula = "{CapProcesso.Empresa} = " + Chr(34) + TblWorkEmp("Empresa") + Chr(34)
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCapProcesso.Show
    End If
    If Button.Key = "CmdGridBI" Then
        FrmGridCapProcessoBI.Show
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
        If Processo <> TxtProcesso Then
            SQL = "SELECT Processo FROM CapProcesso WHERE Processo = " + MSqlStr(TxtProcesso)
            Set TblCapProcesso = AbreTabela.SqlSELECT(SQL)
            If Not (TblCapProcesso.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção ..."
                TxtProcesso.SetFocus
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
    Proximo.SetFocus
    Exit Sub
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
    TxtProcesso.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCapProcesso.MoveFirst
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
    If TblCapProcesso.BOF Then Exit Sub
    TblCapProcesso.MovePrevious
    If TblCapProcesso.BOF Then Exit Sub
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
    If TblCapProcesso.EOF Then Exit Sub
    TblCapProcesso.MoveNext
    If TblCapProcesso.EOF Then Exit Sub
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
    TblCapProcesso.MoveLast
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
    Navega.SelStart = TblCapProcesso.AbsolutePosition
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
    TblCapProcesso.MoveFirst
    TblCapProcesso.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub TxtProcesso_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProcesso.SelStart = 0
    TxtProcesso.SelLength = Len(TxtProcesso)
    TxtProcesso.BackColor = &H80000016
End Sub
Private Sub TxtProcesso_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProcesso = ""
        FocoPoint = True
        Set Foco = Me.TxtProcesso
        FrmGridCapProcesso.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProcesso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProcesso_LostFocus()
    TxtProcesso.BackColor = &H80000005
    MensStatusBar ""
    If JaBaixadoOk = True Then Exit Sub
    If FocoPoint = True Then Exit Sub
    If TxtProcesso.Enabled = False Then Exit Sub
    If TxtProcesso = "" Then
        TxtProcesso.SetFocus
        Exit Sub
    End If
    MascTip = "######-##": MascCpo = TxtProcesso: Mascara: TxtProcesso = MascRet
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtProcesso = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    SQL = "SELECT Processo, Empresa, PagamentoData,Cancelamento  FROM CapProcesso WHERE Processo = " + MSqlStr(TxtProcesso)
    SQL = SQL + "AND Empresa = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Pagar"))
    Set TblCapProcesso = AbreTabela.SqlSELECT(SQL)
    JaBaixadoOk = False
    If Not (TblCapProcesso.EOF) Then
         Ler_Tabela
         If Opcao = "A" Or Opcao = "L" Or Opcao = "G" Then
             If Not (IsNull(TblCapProcesso("Cancelamento"))) Then
                MsgBox "Pagamento Cancelado - Impossível Manutenção...", vbCritical, "Atenção ..."
                TxtProcesso.SetFocus
                Exit Sub
             End If
             If Trim(TxtOkfinanceiro) = "X" Then
                MsgBox "Já Efetivado No Financeiro", vbCritical, "Atenção ..."
                Limpa_Campos
                TxtProcesso.SetFocus
                Exit Sub
           End If
         End If
         If Not (IsNull(TblCapProcesso("PagamentoData"))) Then
            JaBaixadoOk = True
            If Opcao <> "A" Then
                MsgBox "Processo já Baixado", vbCritical, "Atenção ..."
                TxtProcesso.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Processo já Baixado" + Chr(13) + Chr(13) + "Fazer alteração da Baixa ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
            JaBaixadoOk = True
            If Msg = vbNo Then
                Limpa_Campos
                TxtProcesso.SetFocus
                Exit Sub
            Else
                DoEvents
                TxtPagamentodocumento.SetFocus
                DoEvents
                Exit Sub
            End If
        End If
        If Opcao = "V" Then
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Or Opcao = "L" Or Opcao = "G" Then
            MsgBox "Não Cadastrado ou Não `Pentence a esta Empresa", vbInformation, "Atenção ..."
            TxtProcesso.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtFornecedor_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFornecedor.SelStart = 0
    TxtFornecedor.SelLength = Len(TxtFornecedor)
    TxtFornecedor.BackColor = &H80000016
End Sub
Private Sub TxtFornecedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFornecedor = ""
        FocoPoint = True
        Set Foco = FrmCapProcessoBaixa.TxtFornecedor
        FrmGridCadFornecedor.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFornecedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFornecedor_LostFocus()
    TxtFornecedor.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtFornecedor) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtFornecedor: Mascara: TxtFornecedor = MascRet
    End If
    DescricaoFornecedor
End Sub
Private Sub DescricaoFornecedor()
    On Error Resume Next
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TxtFornecedor)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblFornecedorDescricao.Caption = TblCons("Razao")
        Timer1.Enabled = False
        LblFornecedorDescricao.BackColor = &H80000005: LblFornecedorDescricao.ForeColor = &H80000008:
        If TblCons("FisJur") = "J" Then
            CnpjCpfDev = Left(TblCons("CnpjCpf"), 10)
            If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
                SQL = "SELECT Codigo FROM CadCliente WHERE SUBSTR(CnpjCpf,1,10) = " + MSqlStr(CnpjCpfDev)
                Set TblConsDev = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsDev.EOF) Then
                    CodVinc = TblConsDev("Codigo")
                Else
                    CodVinc = ""
                End If
                Set TblConsDev = Nothing
                '****************************************************************************************
                SQL = " SELECT SUM(Valor) AS Total" + Chr(13)
                SQL = SQL + " FROM  RecDocumento" + Chr(13)
                SQL = SQL + " WHERE Pagamento IS NULL" + Chr(13)
                SQL = SQL + " AND   Cliente " + Vinculo_Codigo(CodVinc, "CadCliente") + Chr(13)
                SQL = SQL + " AND   Vencimento <=SYSDATE"
            Else
                SQL = "SELECT Codigo FROM CadDestinatario WHERE SUBSTR(CnpjCpf,1,10) = " + MSqlStr(CnpjCpfDev)
                Set TblConsDev = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsDev.EOF) Then
                    CodVinc = TblConsDev("Codigo")
                Else
                    CodVinc = ""
                End If
                Set TblConsDev = Nothing
                '****************************************************************************************
                SQL = " SELECT Sum(VALOR) AS Total" + Chr(13)
                SQL = SQL + " FROM  CartDocumento" + Chr(13)
                SQL = SQL + " WHERE Pagamento IS NULL" + Chr(13)
                SQL = SQL + " AND   Devedor " + Vinculo_Codigo(CodVinc, "CadDestinatario") + Chr(13)
                SQL = SQL + " AND   Vencimento <=SYSDATE"
                SQL = SQL + " AND   Especie <> 'CR'"
            End If
            Set TblConsDev = AbreTabela.SqlSELECT(SQL)
            Total = TblConsDev("Total")
            Set TblConsDev = Nothing
            If Total <> 0 Then
                LblFornecedorDescricao.ToolTipText = "DUPLO CLICK PARA VER DOCUMENTOS A RECEBER"
                Timer1.Enabled = True
            End If
        End If
    Else
        LblFornecedorDescricao.Caption = ""
        If TxtFornecedor <> "" Then
            MsgBox "Fornecedor não cadastrado", vbExclamation, "Atenção ..."
            TxtFornecedor.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub Timer1_Timer()
    If LblFornecedorDescricao.BackColor = &HC0& Then LblFornecedorDescricao.BackColor = &H80000005: LblFornecedorDescricao.ForeColor = &H80000008: Exit Sub
    If LblFornecedorDescricao.BackColor = &H80000005 Then LblFornecedorDescricao.BackColor = &HC0&:: LblFornecedorDescricao.ForeColor = &H80000005: Exit Sub
End Sub
Private Sub LblFornecedorDescricao_DblClick()
    FraDevedor.Top = 0
    FraDevedor.Left = 5550
    FraDevedor.Visible = True
    DoEvents
    ListaDevedor.Clear
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        SQL = " SELECT Registro,Documento,Especie,Emissao,Vencimento,Valor FROM RecDocumento" + Chr(13)
        SQL = SQL + " WHERE Pagamento IS NULL" + Chr(13)
        SQL = SQL + " AND   Cliente " + Vinculo_Codigo(CodVinc, "CadCliente") + Chr(13)
        SQL = SQL + " AND   Vencimento <=SYSDATE"
        SQL = SQL + " ORDER BY Vencimento"
    Else
        SQL = " SELECT Registro,Documento,Especie,Emissao,Vencimento,Valor FROM CartDocumento" + Chr(13)
        SQL = SQL + " WHERE Pagamento IS NULL" + Chr(13)
        SQL = SQL + " AND   Devedor " + Vinculo_Codigo(CodVinc, "CadDestinatario") + Chr(13)
        SQL = SQL + " AND   Vencimento <=SYSDATE" + Chr(13)
        SQL = SQL + " AND   Especie <> 'CR'"
        SQL = SQL + " ORDER BY Vencimento"
    End If
    
    Set TblConsDev = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDev.EOF) Then
       Tot = 0
       TblConsDev.MoveFirst
       While Not (TblConsDev.EOF)
            Ms = TblConsDev("Registro") + " "
            Ms = Ms + TblConsDev("Especie") + TblConsDev("Documento") + " "
            Ms = Ms + MFormat(TblConsDev("Emissao"), "##/##/##") + " "
            Ms = Ms + MFormat(TblConsDev("Vencimento"), "##/##/##") + " "
            Ms = Ms + MFormat(TblConsDev("Valor"), "9.999.99#,##") + " "
            ListaDevedor.AddItem (Ms)
            Tot = Tot + TblConsDev("Valor")
            TblConsDev.MoveNext
       Wend
    End If
    Set TblConsDev = Nothing
    Ms = "                             TOTAL : " + MFormat(Tot, "9.999.99#,##")
    ListaDevedor.AddItem (Ms)
End Sub
Private Sub TxtEmissao_GotFocus()
    If Opcao = "I" And (TxtEmissao = "" Or Val(TxtEmissao) = 0) Then
        TxtEmissao = CStr(TblWorkEmp("Data"))
    End If
    TxtEmissao.SelStart = 0
    TxtEmissao.SelLength = Len(TxtEmissao)
    TxtEmissao.BackColor = &H80000016
End Sub
Private Sub TxtEmissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmissao_LostFocus()
    TxtEmissao.BackColor = &H80000005
    If Len(TxtEmissao) <> 0 Then
        Set Foco = FrmCapProcessoBaixa.TxtEmissao
        MascTip = "##/##/####": MascCpo = TxtEmissao: Mascara: TxtEmissao = MascRet
    End If
End Sub
Private Sub TxtDocumento_GotFocus()
    TxtDocumento.SelStart = 0
    TxtDocumento.SelLength = Len(TxtDocumento)
    TxtDocumento.BackColor = &H80000016
End Sub
Private Sub TxtDocumento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDocumento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumento_LostFocus()
    TxtDocumento.BackColor = &H80000005
    If TxtDocumento <> "" Then
        MascTip = "########": MascCpo = TxtDocumento: Mascara: TxtDocumento = MascRet
    End If
End Sub
Private Sub TxtEspecie_GotFocus()
    TxtEspecie.SelStart = 0
    TxtEspecie.SelLength = Len(TxtEspecie)
    TxtEspecie.BackColor = &H80000016
End Sub
Private Sub TxtEspecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEspecie_LostFocus()
    TxtEspecie.BackColor = &H80000005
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
        Set Foco = FrmCapProcessoBaixa.TxtBanco
        FrmGridCadBanco.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBanco_LostFocus()
    TxtBanco.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtBanco: Mascara: TxtBanco = MascRet
    End If
    DescricaoBanco
End Sub
Private Sub DescricaoBanco()
    On Error Resume Next
    SQL = "SELECT * FROM CadBanco WHERE Codigo = " + MSqlStr(TxtBanco)
    If TxtBanco <> "000" Then SQL = SQL + Vinculo_GrupoEmpresa("AND", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblBancoDescricao.Caption = TblCons("Banco") + "-" + TblCons("Nome") + " C/C:" + TblCons("Conta")
    Else
        LblBancoDescricao.Caption = ""
        If TxtBanco <> "" Then
            MsgBox "NÃO CADASTRADO OU VÁLIDO PARA ESTA EMPRESA", vbExclamation, "Atenção ..."
            TxtBanco.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDuplicata_GotFocus()
    TxtDuplicata.SelStart = 0
    TxtDuplicata.SelLength = Len(TxtDuplicata)
    TxtDuplicata.BackColor = &H80000016
End Sub
Private Sub TxtDuplicata_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDuplicata_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDuplicata_LostFocus()
    TxtDuplicata.BackColor = &H80000005
End Sub
Private Sub TxtEntrada_GotFocus()
    If Opcao = "I" And (TxtEntrada = "" Or Val(TxtEntrada) = 0) Then
        TxtEntrada = CStr(TblWorkEmp("Data"))
    End If
    TxtEntrada.SelStart = 0
    TxtEntrada.SelLength = Len(TxtEntrada)
    TxtEntrada.BackColor = &H80000016
End Sub
Private Sub TxtEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEntrada_LostFocus()
    TxtEntrada.BackColor = &H80000005
    If Len(TxtEntrada) <> 0 Then
        Set Foco = FrmCapProcessoBaixa.TxtEntrada
        MascTip = "##/##/####": MascCpo = TxtEntrada: Mascara: TxtEntrada = MascRet
    End If
End Sub
Private Sub TxtVencimento_GotFocus()
    If Opcao = "I" And (TxtVencimento = "" Or Val(TxtVencimento) = 0) Then
        TxtVencimento = CStr(TblWorkEmp("Data"))
    End If
    TxtVencimento.SelStart = 0
    TxtVencimento.SelLength = Len(TxtVencimento)
    TxtVencimento.BackColor = &H80000016
End Sub
Private Sub TxtVencimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVencimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVencimento_LostFocus()
    TxtVencimento.BackColor = &H80000005
    If Len(TxtVencimento) <> 0 Then
        Set Foco = FrmCapProcessoBaixa.TxtVencimento
        MascTip = "##/##/####": MascCpo = TxtVencimento: Mascara: TxtVencimento = MascRet
    End If
End Sub
Private Sub TxtProgramacao_GotFocus()
    If Opcao = "I" And (TxtProgramacao = "" Or Val(TxtProgramacao) = 0) Then
        TxtProgramacao = CStr(TblWorkEmp("Data"))
    End If
    TxtProgramacao.SelStart = 0
    TxtProgramacao.SelLength = Len(TxtProgramacao)
    TxtProgramacao.BackColor = &H80000016
End Sub
Private Sub TxtProgramacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProgramacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProgramacao_LostFocus()
    TxtProgramacao.BackColor = &H80000005
    If Len(TxtProgramacao) <> 0 Then
        Set Foco = FrmCapProcessoBaixa.TxtProgramacao
        MascTip = "##/##/####": MascCpo = TxtProgramacao: Mascara: TxtProgramacao = MascRet
    End If
End Sub
Private Sub TxtCf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCf.SelStart = 0
    TxtCf.SelLength = Len(TxtCf)
    TxtCf.BackColor = &H80000016
End Sub
Private Sub TxtCf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCf = ""
        FocoPoint = True
        Set Foco = FrmCapProcessoBaixa.TxtCf
        FrmGridCadBancoCf.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCf_LostFocus()
    TxtCf.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCf) <> 0 Then
        MascTip = "#######": MascCpo = TxtCf: Mascara: TxtCf = MascRet
    End If
    DescricaoCF
End Sub
Private Sub DescricaoCF()
    On Error Resume Next
    SQL = "SELECT * FROM CadBancoCf WHERE Codigo = " + AspTip + TxtCf + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCfDescricao.Caption = TblCons("Nome")
    Else
        LblCfDescricao.Caption = ""
        If TxtCf <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção ..."
            TxtCf.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEmpresa_GotFocus()
    If TxtProcesso <> "" And TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa")
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = FrmCapProcessoBaixa.TxtEmpresa
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
    End If
    DescricaoEmpresa
End Sub
Private Sub DescricaoEmpresa()
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresa + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção ..."
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtOrigem_GotFocus()
    If TxtOrigem = "" And TxtEmpresa <> "" Then TxtOrigem = TxtEmpresa
    MensStatusBar "[F1]-Grid"
    TxtOrigem.SelStart = 0
    TxtOrigem.SelLength = Len(TxtOrigem)
    TxtOrigem.BackColor = &H80000016
End Sub
Private Sub TxtOrigem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtOrigem = ""
        FocoPoint = True
        Set Foco = FrmCapProcessoBaixa.TxtOrigem
        FrmGridCadOrigem.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOrigem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOrigem_LostFocus()
    TxtOrigem.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtOrigem) <> 0 Then
        MascTip = "##": MascCpo = TxtOrigem: Mascara: TxtOrigem = MascRet
    End If
    DescricaoOrigem
End Sub
Private Sub DescricaoOrigem()
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtOrigem + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblOrigemDescricao.Caption = TblCons("Nome")
    Else
        LblOrigemDescricao.Caption = ""
        If TxtOrigem <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção ..."
            TxtOrigem.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtMoeda_GotFocus()
    If Opcao = "I" Then TxtMoeda = "R$"
    MensStatusBar "[F1]-Grid"
    TxtMoeda.SelStart = 0
    TxtMoeda.SelLength = Len(TxtMoeda)
    TxtMoeda.BackColor = &H80000016
End Sub
Private Sub TxtMoeda_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtMoeda = ""
        FocoPoint = True
        Set Foco = FrmCapProcessoBaixa.TxtMoeda
        FrmGridCadMoeda.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtMoeda_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtMoeda_LostFocus()
    TxtMoeda.BackColor = &H80000005
    MensStatusBar ""
    DescricaoMoeda
End Sub
Private Sub DescricaoMoeda()
    On Error Resume Next
    SQL = "SELECT * FROM CadMoeda WHERE Codigo = " + AspTip + TxtMoeda + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If (TblCons.EOF) Then
        If TxtMoeda <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção ..."
            TxtMoeda.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtVlrdocumento_GotFocus()
    TxtVlrdocumento.SelStart = 0
    TxtVlrdocumento.SelLength = Len(TxtVlrdocumento)
    TxtVlrdocumento.BackColor = &H80000016
End Sub
Private Sub TxtVlrdocumento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVlrdocumento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlrdocumento_LostFocus()
    TxtVlrdocumento.BackColor = &H80000005
    If Len(TxtVlrdocumento) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVlrdocumento: Mascara: TxtVlrdocumento = MascRet
    End If
End Sub
Private Sub TxtVlrprocesso_GotFocus()
    TxtVlrprocesso.SelStart = 0
    TxtVlrprocesso.SelLength = Len(TxtVlrprocesso)
    TxtVlrprocesso.BackColor = &H80000016
End Sub
Private Sub TxtVlrprocesso_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVlrprocesso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlrprocesso_LostFocus()
    TxtVlrprocesso.BackColor = &H80000005
    If Len(TxtVlrprocesso) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVlrprocesso: Mascara: TxtVlrprocesso = MascRet
        If CDbl(TxtVlrprocesso) > CDbl(TxtVlrdocumento) Then TxtVlrdocumento.SetFocus
    End If
    Diferenca
End Sub
Private Sub TxtVlrJuros_GotFocus()
    TxtVlrJuros.SelStart = 0
    TxtVlrJuros.SelLength = Len(TxtVlrJuros)
    TxtVlrJuros.BackColor = &H80000016
End Sub
Private Sub TxtVlrJuros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVlrJuros_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlrJuros_LostFocus()
    TxtVlrJuros.BackColor = &H80000005
    If Len(TxtVlrJuros) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVlrJuros: Mascara: TxtVlrJuros = MascRet
    End If
End Sub
Private Sub TxtVlrDesconto_GotFocus()
    MensStatusBar "[F9/DuploClick]-Detalhar"
    TxtVlrdesconto.SelStart = 0
    TxtVlrdesconto.SelLength = Len(TxtVlrdesconto)
    TxtVlrdesconto.BackColor = &H80000016
End Sub
Private Sub TxtVlrDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtVlrdesconto_DblClick
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVlrDesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 13 Then
        If Opcao = "D" Then TxtVlrJuros.SetFocus: Exit Sub
        If Opcao = "B" Then Botao_Gravar: Exit Sub
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlrDesconto_LostFocus()
    MensStatusBar ""
    TxtVlrdesconto.BackColor = &H80000005
    If Len(TxtVlrdesconto) <> 0 Then
        If CDbl(TxtVlrprocesso) < 0 Then
            MascTip = "999999999999#,##": MascCpo = TxtVlrdesconto: Mascara: TxtVlrdesconto = "-" + Trim(MascRet)
        End If
        MascTip = "999999999999#,##": MascCpo = TxtVlrdesconto: Mascara: TxtVlrdesconto = MascRet
        If CDbl(TxtVlrdesconto) <> 0 Then TxtDatadesconto = CStr(TblWorkEmp("Data"))
    End If
End Sub
Private Sub TxtVlrdesconto_DblClick()
    CarregaDesconto
    TxtTipoDesconto.SetFocus
End Sub
Private Sub CarregaDesconto()
    Exit Sub
    
    SQL = "SELECT * FROM CapProcessoDescTipo WHERE Processo = " + MSqlStr(TxtProcesso) + " ORDER BY Tipo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        FraDesconto.Visible = True
        TblCons.MoveFirst
        ListaDesconto.Clear
        While Not (TblCons.EOF)
            MascTip = "9999999999#.##": MascCpo = TblCons("Valor"): Mascara
            ListaDesconto.AddItem (TblCons("Tipo") + MascRet)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
End Sub
Private Sub ListaDesconto_DblClick()
    Lista = ListaDesconto
    For A = 0 To ListaDesconto.ListCount - 1
        If ListaDesconto.List(A) = Lista Then ListaDesconto.RemoveItem (A)
    Next A
    TxtTipoDesconto.SetFocus
End Sub
Private Sub TxtTipoDesconto_GotFocus()
    VrDesconto = 0
    For A = 0 To ListaDesconto.ListCount - 1
        VrDesconto = VrDesconto + Val(Mid(ListaDesconto.List(A), 4))
    Next A
    MascTip = "999999999999#,##": MascCpo = VrDesconto: Mascara: TxtVlrdesconto = MascRet
    MensStatusBar "[F1]-Grid"
    TxtTipoDesconto.SelStart = 0
    TxtTipoDesconto.SelLength = Len(TxtTipoDesconto)
    TxtTipoDesconto.BackColor = &H80000016
End Sub
Private Sub TxtTipoDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoDesconto = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoDesconto
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoDesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtTipoDesconto = "" Then
            FraDesconto.Visible = False
            TxtVlrdesconto.SetFocus
            Exit Sub
        End If
        SendKeys "{TAB}": Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoDesconto_LostFocus()
    TxtTipoDesconto.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoDesconto) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoDesconto: Mascara: TxtTipoDesconto = MascRet
        For A = 0 To ListaDesconto.ListCount - 1
            If Left(ListaDesconto.List(A), 3) = TxtTipoDesconto Then
                MsgBox "Tipo Desconto Já cadastrado", vbExclamation, "Atenção ..."
                TxtTipoDesconto.SetFocus
                Exit Sub
            End If
        Next A
        DescricaoTipoDesconto
    End If
End Sub
Private Sub DescricaoTipoDesconto()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoDesconto + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox TblCons("Nome"), , "Descontos"
    Else
        LblTipoDescontoDescricao.Caption = ""
        If TxtTipoDesconto <> "" Then
            MsgBox "Tipo Desconto não cadastrado", vbExclamation, "Atenção ..."
            TxtTipoDesconto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoDescontoVr_GotFocus()
    TxtTipoDescontoVr.SelStart = 0
    TxtTipoDescontoVr.SelLength = Len(TxtTipoDescontoVr)
    TxtTipoDescontoVr.BackColor = &H80000016
End Sub
Private Sub TxtTipoDescontoVr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then
        If Opcao = "D" Then
            Botao_Gravar
            Exit Sub
        Else
            SendKeys "{TAB}"
        End If
    End If
End Sub
Private Sub TxtTipoDescontoVr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 13 Then
        If Opcao = "D" Then
            Botao_Gravar
            Exit Sub
        Else
            SendKeys "{TAB}"
            Exit Sub
        End If
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoDescontoVr_LostFocus()
    TxtTipoDescontoVr.BackColor = &H80000005
    If Len(TxtTipoDescontoVr) <> 0 Then
        MascTip = "9999999999#.##": MascCpo = TxtTipoDescontoVr: Mascara: TxtTipoDescontoVr = MascRet
        ListaDesconto.AddItem (TxtTipoDesconto + MascRet)
        If TxtProcesso <> "" Then
            VrDesconto = 0
            For A = 0 To ListaDesconto.ListCount - 1
                VrDesconto = VrDesconto + Val(Mid(ListaDesconto.List(A), 4))
            Next A
            MascTip = "999999999999#,##": MascCpo = VrDesconto: Mascara: TxtVlrdesconto = MascRet
        End If
        If Abs(TxtVlrdesconto) > Abs(TxtVlrprocesso) Then
            MsgBox "Total de Desconto maior que o processo", vbExclamation, "Atenção ..."
            ListaDesconto.Clear
            TxtVlrdesconto = ""
            TxtTipoDesconto.SetFocus
        End If
        TxtTipoDesconto = ""
        TxtTipoDescontoVr = ""
        TxtTipoDesconto.SetFocus
    End If
End Sub
Private Sub TxtDataDesconto_GotFocus()
    If TxtDatadesconto = "" And Len(TxtVlrdesconto) <> 0 Then
        TxtDatadesconto = CStr(TblWorkEmp("Data"))
    Else
        SendKeys "{TAB}"
        Exit Sub
    End If
    TxtDatadesconto.SelStart = 0
    TxtDatadesconto.SelLength = Len(TxtDatadesconto)
    TxtDatadesconto.BackColor = &H80000016
End Sub
Private Sub TxtDataDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataDesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "G" Then
            TxtPagamentodocumento.SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataDesconto_LostFocus()
    TxtDatadesconto.BackColor = &H80000005
    If Len(TxtDatadesconto) <> 0 Then
        Set Foco = FrmCapProcessoBaixa.TxtDatadesconto
        MascTip = "##/##/####": MascCpo = TxtDatadesconto: Mascara: TxtDatadesconto = MascRet
    End If
End Sub
Private Sub TxtPagamentodata_GotFocus()
    If Val(TxtPagamentodocumento) = 0 And TxtCancelado = "" Then SendKeys "{TAB}": Exit Sub
    If (TxtPagamentodata = "" Or Val(TxtPagamentodata) = 0) Then
        TxtPagamentodata = CStr(TblWorkEmp("Data"))
    End If
    TxtPagamentodata.SelStart = 0
    TxtPagamentodata.SelLength = Len(TxtPagamentodata)
    TxtPagamentodata.BackColor = &H80000016
End Sub
Private Sub TxtPagamentodata_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamentodata_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagamentodata_LostFocus()
    TxtPagamentodata.BackColor = &H80000005
    If Len(TxtPagamentodata) <> 0 Then
        Set Foco = FrmCapProcessoBaixa.TxtPagamentodata
        MascTip = "##/##/####": MascCpo = TxtPagamentodata: Mascara: TxtPagamentodata = MascRet
    End If
End Sub
Private Sub TxtPagamentoespecie_GotFocus()
    If Val(TxtPagamentodocumento) = 0 And TxtCancelado = "" Then SendKeys "{TAB}": Exit Sub
    TxtPagamentoespecie.SelStart = 0
    TxtPagamentoespecie.SelLength = Len(TxtPagamentoespecie)
    TxtPagamentoespecie.BackColor = &H80000016
End Sub
Private Sub TxtPagamentoespecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamentoespecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If TxtPagamentodocumento <> "" And TxtPagamentoespecie = "" Then
        TxtPagamentoespecie.SetFocus
    End If
End Sub
Private Sub TxtPagamentoespecie_LostFocus()
    TxtPagamentoespecie.BackColor = &H80000005
End Sub
Private Sub TxtPagamentodocumento_GotFocus()
    TxtPagamentodocumento.SelStart = 0
    TxtPagamentodocumento.SelLength = Len(TxtPagamentodocumento)
    TxtPagamentodocumento.BackColor = &H80000016
    If Opcao = "L" And TxtPagamentodocumento <> "" Then
        MascTip = "999999999999#.##": MascCpo = TxtPagamentovalor: Mascara: TxtPagamentovalor = MascRet
        If Val(TxtPagamentovalor) = 0 Then
            If TxtVlrdesconto <> "" Then
                Liquido = CStr(CDbl(TxtVlrprocesso) - CDbl(TxtVlrdesconto))
            Else
                Liquido = CStr(CDbl(TxtVlrprocesso))
            End If
            MascTip = "999999999999#,##": MascCpo = Liquido: Mascara: TxtPagamentovalor = MascRet
        End If
        Botao_Gravar
    End If
End Sub
Private Sub TxtPagamentodocumento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamentodocumento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagamentodocumento_LostFocus()
    TxtPagamentodocumento.BackColor = &H80000005
    If Val(TxtPagamentodocumento) = 0 And TxtCancelado = "" Then
        LblVrDif = ""
        TxtPagamentodata = ""
        TxtPagamentoespecie = ""
        TxtPagamentodocumento = ""
        TxtPagamentobanco = ""
        TxtPagamentovalor = ""
        TxtDebconta = ""
        TxtPagamentoRecibo = ""
        TxtPreDatado = ""
        TxtOkfinanceiro = ""
        'PC 12/11/03
        'Relatorio = ""
        'Autorizado = ""
        LblPagamentobancoDescricao.Caption = ""
    End If
End Sub
Private Sub TxtPagamentoBanco_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtPagamentobanco.SelStart = 0
    TxtPagamentobanco.SelLength = Len(TxtPagamentobanco)
    TxtPagamentobanco.BackColor = &H80000016
End Sub
Private Sub TxtPagamentoBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtPagamentobanco = ""
        FocoPoint = True
        Set Foco = FrmCapProcessoBaixa.TxtPagamentobanco
        FrmGridCadBanco.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamentoBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagamentoBanco_LostFocus()
    TxtPagamentobanco.BackColor = &H80000005
    MensStatusBar ""
    If TxtPagamentodocumento = "" Then Exit Sub
    If Len(TxtPagamentobanco) <> 0 Then
        MascTip = "###": MascCpo = TxtPagamentobanco: Mascara: TxtPagamentobanco = MascRet
        DescricaoPagamentoBanco
    End If
End Sub
Private Sub DescricaoPagamentoBanco()
    If TxtPagamentobanco = "" Then LblPagamentobancoDescricao.Caption = "": Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadBanco WHERE Codigo = " + MSqlStr(TxtPagamentobanco)
    SQL = SQL + Vinculo_GrupoEmpresa("AND", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblPagamentobancoDescricao.Caption = TblCons("Banco") + "-" + TblCons("Nome") + " C/C:" + TblCons("Conta")
    Else
        LblPagamentobancoDescricao.Caption = ""
        If TxtBanco <> "" And TxtPagamentobanco.Enabled = True Then
            MsgBox "NÃO CADASTRADO OU VÁLIDO PARA ESTA EMPRESA", vbExclamation, "Atenção ..."
            TxtPagamentobanco.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtPagamentovalor_GotFocus()
    If Val(TxtPagamentodocumento) = 0 And TxtCancelado = "" Then SendKeys "{TAB}": Exit Sub
    If Val(TxtPagamentodocumento) = 0 Then SendKeys "{TAB}": Exit Sub
    MascTip = "999999999999#.##": MascCpo = TxtPagamentovalor: Mascara: TxtPagamentovalor = MascRet
    If TxtVlrdesconto <> "" Then
        Liquido = CStr(CDbl(TxtVlrprocesso) - CDbl(TxtVlrdesconto))
    Else
        Liquido = CStr(CDbl(TxtVlrprocesso))
    End If
    If TxtVlrJuros <> "" Then
        Liquido = CStr(Liquido + CDbl(TxtVlrJuros))
    Else
        Liquido = CStr(Liquido)
    End If
    MascTip = "999999999999#,##": MascCpo = Liquido: Mascara: TxtPagamentovalor = MascRet
    'End If
    TxtPagamentovalor.SelStart = 0
    TxtPagamentovalor.SelLength = Len(TxtPagamentovalor)
    TxtPagamentovalor.BackColor = &H80000016
End Sub
Private Sub TxtPagamentovalor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamentovalor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagamentovalor_LostFocus()
    If Len(TxtPagamentovalor) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtPagamentovalor: Mascara: TxtPagamentovalor = MascRet
        If CDbl(TxtVlrprocesso) < 0 And CDbl(TxtPagamentovalor) > 0 Then
            TxtPagamentovalor = "-" + Trim(MascRet)
        End If
        Diferenca
    End If
End Sub
Private Sub Diferenca()
    LblDif = "Diferença :"
    LblVrDif = "0.00"
    If TxtPagamentovalor = "" Then Exit Sub
    If CDbl(TxtPagamentovalor) = 0 Then Exit Sub
    If CDbl(TxtPagamentovalor) - CDbl(TxtVlrprocesso) = 0 Then
        LblDif = "Diferença :"
        LblVrDif = "0.00"
    Else
        Pgo = CDbl(TxtPagamentovalor) * 100
        Vlr = CDbl(TxtVlrprocesso) * 100
        Dif = Abs(Pgo - Vlr) / 100
        MascTip = "999999999999#,##": MascCpo = Dif: Mascara
        LblVrDif = MascRet
        If CDbl(TxtPagamentovalor) > CDbl(TxtVlrprocesso) Then
            LblDif = "Juros de  :"
        Else
            LblDif = "Desconto  :"
        End If
    End If
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtDebconta_DblClick()
    If Val(TxtPagamentodocumento) = 0 And TxtCancelado = "" Then SendKeys "{TAB}": Exit Sub
    If Trim(TxtDebconta) = "" Then TxtDebconta = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtDebconta) = "X" Then TxtDebconta = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtDebconta_GotFocus()
    TxtDebconta.SelStart = 0
    TxtDebconta.SelLength = Len(TxtDebconta)
    TxtDebconta.BackColor = &H80000016
End Sub
Private Sub TxtDebconta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebconta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtDebconta_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebconta_LostFocus()
    TxtDebconta.BackColor = &H80000005
End Sub
Private Sub TxtPagamentoRecibo_DblClick()
    If Val(TxtPagamentodocumento) = 0 And TxtCancelado = "" Then SendKeys "{TAB}": Exit Sub
    If Trim(TxtPagamentoRecibo) = "" Then TxtPagamentoRecibo = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtPagamentoRecibo) = "X" Then TxtPagamentoRecibo = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPagamentoRecibo_GotFocus()
    TxtPagamentoRecibo.SelStart = 0
    TxtPagamentoRecibo.SelLength = Len(TxtPagamentoRecibo)
    TxtPagamentoRecibo.BackColor = &H80000016
End Sub
Private Sub TxtPagamentoRecibo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamentoRecibo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtPagamentoRecibo_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagamentoRecibo_LostFocus()
    TxtPagamentoRecibo.BackColor = &H80000005
End Sub
Private Sub TxtPreDatado_GotFocus()
    If (TxtPreDatado = "" Or Val(TxtPreDatado) = 0) And TxtDocumento <> "" Then
        TxtPreDatado = CStr(TblWorkEmp("Data"))
    End If
    TxtPreDatado.SelStart = 0
    TxtPreDatado.SelLength = Len(TxtPreDatado)
    TxtPreDatado.BackColor = &H80000016
End Sub
Private Sub TxtPreDatado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPreDatado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPreDatado_LostFocus()
    TxtPreDatado.BackColor = &H80000005
    If Len(TxtPreDatado) <> 0 Then
        Set Foco = FrmCapProcessoBaixa.TxtPreDatado
        MascTip = "##/##/####": MascCpo = TxtPreDatado: Mascara: TxtPreDatado = MascRet
    End If
    If Val(TxtPagamentodocumento) = 0 And TxtCancelado = "" Then
        LblVrDif = ""
        TxtPagamentodata = ""
        TxtPagamentoespecie = ""
        TxtPagamentodocumento = ""
        TxtPagamentobanco = ""
        TxtPagamentovalor = ""
        TxtDebconta = ""
        TxtPreDatado = ""
        LblPagamentobancoDescricao.Caption = ""
    End If
End Sub
Private Sub TxtTipoEntrada_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoEntrada.SelStart = 0
    TxtTipoEntrada.SelLength = Len(TxtTipoEntrada)
    TxtTipoEntrada.BackColor = &H80000016
End Sub
Private Sub TxtTipoEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoEntrada = ""
        FocoPoint = True
        Set Foco = FrmCapProcessoBaixa.TxtTipoEntrada
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoEntrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoEntrada_LostFocus()
    TxtTipoEntrada.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoEntrada) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoEntrada: Mascara: TxtTipoEntrada = MascRet
    End If
    DescricaoTipoEntrada
End Sub
Private Sub DescricaoTipoEntrada()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoEntrada + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoEntradaDescricao.Caption = TblCons("Nome")
    Else
        LblTipoEntradaDescricao.Caption = ""
        If TxtTipoEntrada <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção ..."
            TxtTipoEntrada.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipopagamento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoPagamento.SelStart = 0
    TxtTipoPagamento.SelLength = Len(TxtTipoPagamento)
    TxtTipoPagamento.BackColor = &H80000016
End Sub
Private Sub TxtTipopagamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoPagamento = ""
        FocoPoint = True
        Set Foco = FrmCapProcessoBaixa.TxtTipoPagamento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipopagamento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipopagamento_LostFocus()
    TxtTipoPagamento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoPagamento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoPagamento: Mascara: TxtTipoPagamento = MascRet
    End If
    DescricaoTipopagamento
End Sub
Private Sub DescricaoTipopagamento()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoPagamento + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoPagamentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoPagamentoDescricao.Caption = ""
        If TxtTipoPagamento <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção ..."
            TxtTipoPagamento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtOkboleto_DblClick()
    If Trim(TxtOkboleto) = "" Then TxtOkboleto = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtOkboleto) = "X" Then TxtOkboleto = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOkboleto_GotFocus()
    TxtOkboleto.SelStart = 0
    TxtOkboleto.SelLength = Len(TxtOkboleto)
    TxtOkboleto.BackColor = &H80000016
End Sub
Private Sub TxtOkboleto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOkboleto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOkboleto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOkboleto_LostFocus()
    TxtOkboleto.BackColor = &H80000005
End Sub
Private Sub TxtOkDesconto_DblClick()
    If Trim(TxtOkdesconto) = "" Then TxtOkdesconto = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtOkdesconto) = "X" Then TxtOkdesconto = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOkDesconto_GotFocus()
    TxtOkdesconto.SelStart = 0
    TxtOkdesconto.SelLength = Len(TxtOkdesconto)
    TxtOkdesconto.BackColor = &H80000016
End Sub
Private Sub TxtOkDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOkDesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOkDesconto_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOkDesconto_LostFocus()
    TxtOkdesconto.BackColor = &H80000005
End Sub
Private Sub TxtOkcontabil_DblClick()
    If Trim(TxtOkcontabil) = "" Then TxtOkcontabil = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtOkcontabil) = "X" Then TxtOkcontabil = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOkcontabil_GotFocus()
    TxtOkcontabil.SelStart = 0
    TxtOkcontabil.SelLength = Len(TxtOkcontabil)
    TxtOkcontabil.BackColor = &H80000016
End Sub
Private Sub TxtOkcontabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOkcontabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOkcontabil_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOkcontabil_LostFocus()
    TxtOkcontabil.BackColor = &H80000005
End Sub
Private Sub TxtOkMarcado_DblClick()
    If Trim(TxtOkmarcado) = "" Then TxtOkmarcado = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtOkmarcado) = "X" Then TxtOkmarcado = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOkMarcado_GotFocus()
    TxtOkmarcado.SelStart = 0
    TxtOkmarcado.SelLength = Len(TxtOkmarcado)
    TxtOkmarcado.BackColor = &H80000016
End Sub
Private Sub TxtOkMarcado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOkMarcado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOkMarcado_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOkMarcado_LostFocus()
    TxtOkmarcado.BackColor = &H80000005
End Sub
Private Sub TxtOkefetivado_DblClick()
    If Trim(TxtOkEfetivado) = "" Then TxtOkEfetivado = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtOkEfetivado) = "X" Then TxtOkEfetivado = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOkEfetivado_GotFocus()
    TxtOkEfetivado.SelStart = 0
    TxtOkEfetivado.SelLength = Len(TxtOkEfetivado)
    TxtOkEfetivado.BackColor = &H80000016
End Sub
Private Sub TxtOkEfetivado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOkEfetivado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOkefetivado_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOkEfetivado_LostFocus()
    TxtOkEfetivado.BackColor = &H80000005
End Sub
Private Sub TxtOkfinanceiro_DblClick()
    If Trim(TxtOkfinanceiro) = "" Then TxtOkfinanceiro = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtOkfinanceiro) = "X" Then TxtOkfinanceiro = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtOkfinanceiro_GotFocus()
    TxtOkfinanceiro.SelStart = 0
    TxtOkfinanceiro.SelLength = Len(TxtOkfinanceiro)
    TxtOkfinanceiro.BackColor = &H80000016
End Sub
Private Sub TxtOkfinanceiro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOkfinanceiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtOkfinanceiro_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOkfinanceiro_LostFocus()
    TxtOkfinanceiro.BackColor = &H80000005
End Sub
Private Sub TxtBarra_GotFocus()
    TxtBarra.SelStart = 0
    TxtBarra.SelLength = Len(TxtBarra)
    TxtBarra.BackColor = &H80000016
End Sub
Private Sub TxtBarra_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBarra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBarra_LostFocus()
    TxtBarra.BackColor = &H80000005
End Sub
Private Sub TxtBarraLote_GotFocus()
    TxtBarraLote.SelStart = 0
    TxtBarraLote.SelLength = Len(TxtBarraLote)
    TxtBarraLote.BackColor = &H80000016
End Sub
Private Sub TxtBarraLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBarraLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBarraLote_LostFocus()
    TxtBarraLote.BackColor = &H80000005
    If TxtDocumento <> "" Then
        MascTip = "######": MascCpo = TxtBarraLote: Mascara: TxtBarraLote = MascRet
    End If
End Sub
Private Sub TxtGemusuario_GotFocus()
    If TxtGemusuario = "" And TxtProcesso <> "" Then TxtGemusuario = UsuarioOracle
    TxtGemusuario.SelStart = 0
    TxtGemusuario.SelLength = Len(TxtGemusuario)
    TxtGemusuario.BackColor = &H80000016
End Sub
Private Sub TxtGemusuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGemusuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGemusuario_LostFocus()
    TxtGemusuario.BackColor = &H80000005
End Sub
Private Sub TxtGemRegistro_GotFocus()
    TxtGemregistro.SelStart = 0
    TxtGemregistro.SelLength = Len(TxtGemregistro)
    TxtGemregistro.BackColor = &H80000016
End Sub
Private Sub TxtGemRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGemRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGemRegistro_LostFocus()
    TxtGemregistro.BackColor = &H80000005
    If TxtGemregistro <> "" Then
        MascTip = "########": MascCpo = TxtGemregistro: Mascara: TxtGemregistro = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
