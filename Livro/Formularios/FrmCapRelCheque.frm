VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCapRelCheque 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Emissão de Cheques para Processos em Aberto"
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
   Icon            =   "FrmCapRelCheque.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   10717.03
   ScaleMode       =   0  'User
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   Begin VB.CheckBox ChkImpCh 
      Caption         =   "Imprimir o Cheque"
      ForeColor       =   &H00C00000&
      Height          =   435
      Left            =   5760
      TabIndex        =   80
      Top             =   5910
      Value           =   1  'Checked
      Width           =   1035
   End
   Begin VB.CommandButton CmdImpRecibo 
      Caption         =   "&Recibo"
      Height          =   418
      Left            =   7140
      TabIndex        =   74
      Top             =   5947
      Width           =   1000
   End
   Begin VB.CommandButton CmdSelCancel 
      Caption         =   "&Cancelar"
      Height          =   400
      Left            =   9300
      TabIndex        =   75
      Top             =   5947
      Width           =   1000
   End
   Begin VB.CommandButton CmdSair 
      Caption         =   "&Sair"
      Height          =   418
      Left            =   10380
      TabIndex        =   76
      Top             =   5947
      Width           =   1000
   End
   Begin VB.CommandButton CmdImpOk 
      Caption         =   "&Imprimir e Baixar"
      Height          =   418
      Left            =   8200
      TabIndex        =   73
      Top             =   5947
      Width           =   1000
   End
   Begin Threed.SSFrame SSFrame4 
      Height          =   765
      Left            =   5760
      TabIndex        =   71
      Top             =   5100
      Width           =   5595
      _Version        =   65536
      _ExtentX        =   9869
      _ExtentY        =   1349
      _StockProps     =   14
      Caption         =   "Favorecido"
      ForeColor       =   128
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.TextBox TxtFavorecido 
         Height          =   285
         Left            =   60
         MaxLength       =   50
         TabIndex        =   72
         Top             =   300
         Width           =   5445
      End
   End
   Begin Threed.SSFrame SSFrame1 
      Height          =   3735
      Left            =   90
      TabIndex        =   62
      Top             =   2550
      Width           =   5595
      _Version        =   65536
      _ExtentX        =   9878
      _ExtentY        =   6588
      _StockProps     =   14
      Caption         =   "Processos Selecionados"
      ForeColor       =   128
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.TextBox TxtBarraBusca 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   690
         MaxLength       =   47
         TabIndex        =   78
         Top             =   3390
         Width           =   4830
      End
      Begin VB.CommandButton CmdBarra 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   120
         Picture         =   "FrmCapRelCheque.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   77
         Top             =   3240
         Width           =   555
      End
      Begin VB.CommandButton CmdTodos 
         Caption         =   ">>>>>>>>"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   120
         TabIndex        =   64
         Top             =   2970
         Width           =   5400
      End
      Begin VB.ListBox ListaSelecao 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2340
         Left            =   120
         Sorted          =   -1  'True
         TabIndex        =   63
         Top             =   270
         Width           =   5400
      End
      Begin VB.Label LblBco 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   300
         Left            =   120
         TabIndex        =   82
         Top             =   2640
         Width           =   5400
      End
      Begin VB.Image Image2 
         Height          =   270
         Left            =   5190
         Picture         =   "FrmCapRelCheque.frx":0BD4
         Stretch         =   -1  'True
         Top             =   3240
         Visible         =   0   'False
         Width           =   390
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         Caption         =   "&Código de Barra :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   690
         TabIndex        =   79
         Top             =   3210
         Width           =   1095
      End
      Begin VB.Image Image1 
         Height          =   330
         Left            =   4770
         Picture         =   "FrmCapRelCheque.frx":149E
         Stretch         =   -1  'True
         Top             =   3240
         Visible         =   0   'False
         Width           =   330
      End
   End
   Begin Threed.SSFrame FraImprimir 
      Height          =   2475
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   11325
      _Version        =   65536
      _ExtentX        =   19976
      _ExtentY        =   4366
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
      Begin VB.Frame Frame1 
         Caption         =   "Classificação"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   2200
         Left            =   4620
         TabIndex        =   29
         Top             =   180
         Width           =   2685
         Begin VB.CheckBox ChkRelatorio 
            Caption         =   "Analisar Relatório"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   435
            Left            =   1530
            TabIndex        =   81
            Top             =   1650
            Value           =   1  'Checked
            Width           =   1100
         End
         Begin VB.OptionButton OptClassificacao 
            Caption         =   "&Programação"
            Height          =   210
            Index           =   5
            Left            =   1300
            TabIndex        =   35
            Top             =   750
            Width           =   1350
         End
         Begin VB.CheckBox ChkRecibo 
            Caption         =   "Emissão de Recibos"
            ForeColor       =   &H00FF0000&
            Height          =   315
            Left            =   90
            TabIndex        =   39
            Top             =   1410
            Width           =   2385
         End
         Begin VB.CheckBox ChkConcatenar 
            Caption         =   "Concatenar Processos"
            Height          =   315
            Left            =   90
            TabIndex        =   38
            Top             =   1140
            Width           =   2385
         End
         Begin VB.CheckBox ChkGravar 
            Caption         =   "Gravar Pagamento"
            ForeColor       =   &H000000C0&
            Height          =   315
            Left            =   90
            TabIndex        =   37
            Top             =   900
            Value           =   1  'Checked
            Width           =   1995
         End
         Begin VB.CommandButton CmdSelOK 
            Caption         =   "&OK"
            Height          =   400
            Left            =   90
            TabIndex        =   40
            Top             =   1710
            Width           =   1200
         End
         Begin VB.OptionButton OptClassificacao 
            Caption         =   "&Processo"
            Height          =   210
            Index           =   0
            Left            =   80
            TabIndex        =   31
            Top             =   250
            Value           =   -1  'True
            Width           =   1220
         End
         Begin VB.OptionButton OptClassificacao 
            Caption         =   "&Fornecedor"
            Height          =   210
            Index           =   1
            Left            =   1300
            TabIndex        =   32
            Top             =   270
            Width           =   1350
         End
         Begin VB.OptionButton OptClassificacao 
            Caption         =   "&CF"
            Height          =   210
            Index           =   2
            Left            =   90
            TabIndex        =   33
            Top             =   480
            Width           =   1220
         End
         Begin VB.OptionButton OptClassificacao 
            Caption         =   "&Banco"
            Height          =   210
            Index           =   3
            Left            =   1300
            TabIndex        =   34
            Top             =   510
            Width           =   1350
         End
         Begin VB.OptionButton OptClassificacao 
            Caption         =   "&Vencimento"
            Height          =   210
            Index           =   4
            Left            =   90
            TabIndex        =   36
            Top             =   720
            Width           =   1220
         End
      End
      Begin Threed.SSFrame FraCod 
         Height          =   2250
         Left            =   120
         TabIndex        =   30
         Top             =   150
         Width           =   4365
         _Version        =   65536
         _ExtentX        =   7699
         _ExtentY        =   3969
         _StockProps     =   14
         Caption         =   "Filtros"
         ForeColor       =   128
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtProgramacaoIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   1400
            MaxLength       =   10
            TabIndex        =   22
            Top             =   1605
            Width           =   1150
         End
         Begin VB.TextBox TxtProgramacaoFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   24
            Top             =   1605
            Width           =   1150
         End
         Begin VB.TextBox TxtEntradaIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   1400
            MaxLength       =   10
            TabIndex        =   6
            Top             =   485
            Width           =   1150
         End
         Begin VB.TextBox TxtEntradaFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   8
            Top             =   485
            Width           =   1150
         End
         Begin VB.TextBox TxtOrigemFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   3120
            MaxLength       =   2
            TabIndex        =   20
            Top             =   1320
            Width           =   1150
         End
         Begin VB.TextBox TxtOrigemIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   1400
            MaxLength       =   2
            TabIndex        =   18
            Top             =   1320
            Width           =   1150
         End
         Begin VB.TextBox TxtBancoFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   16
            Top             =   1035
            Width           =   1150
         End
         Begin VB.TextBox TxtBancoIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   1400
            MaxLength       =   10
            TabIndex        =   14
            Top             =   1035
            Width           =   1150
         End
         Begin VB.TextBox TxtRelatorioFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   28
            Top             =   1900
            Width           =   1150
         End
         Begin VB.TextBox TxtRelatorioIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   1400
            MaxLength       =   10
            TabIndex        =   26
            Top             =   1900
            Width           =   1150
         End
         Begin VB.TextBox TxtForFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   12
            Top             =   770
            Width           =   1150
         End
         Begin VB.TextBox TxtForIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   1400
            MaxLength       =   10
            TabIndex        =   10
            Top             =   770
            Width           =   1150
         End
         Begin VB.TextBox TxtProcFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   4
            Top             =   200
            Width           =   1150
         End
         Begin VB.TextBox TxtProcIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   280
            Left            =   1400
            MaxLength       =   10
            TabIndex        =   2
            Top             =   200
            Width           =   1150
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Programação :"
            Height          =   210
            Left            =   300
            TabIndex        =   21
            Top             =   1605
            Width           =   1050
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   23
            Top             =   1605
            Width           =   120
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Entrada:"
            Height          =   210
            Left            =   300
            TabIndex        =   5
            Top             =   480
            Width           =   600
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   7
            Top             =   480
            Width           =   120
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   19
            Top             =   1320
            Width           =   120
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Empr.Origem :"
            Height          =   210
            Left            =   300
            TabIndex        =   17
            Top             =   1320
            Width           =   1005
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   15
            Top             =   1035
            Width           =   120
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Banco :"
            Height          =   210
            Left            =   300
            TabIndex        =   13
            Top             =   1035
            Width           =   555
         End
         Begin VB.Label LblRelA 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   27
            Top             =   1900
            Width           =   120
         End
         Begin VB.Label LblRel 
            AutoSize        =   -1  'True
            Caption         =   "Relatório :"
            Height          =   210
            Left            =   300
            TabIndex        =   25
            Top             =   1900
            Width           =   720
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   11
            Top             =   765
            Width           =   120
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Fornecedor :"
            Height          =   210
            Left            =   300
            TabIndex        =   9
            Top             =   765
            Width           =   930
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   3
            Top             =   195
            Width           =   120
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Processos :"
            Height          =   210
            Left            =   300
            TabIndex        =   1
            Top             =   195
            Width           =   870
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   0
         Top             =   0
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin Threed.SSFrame SSFrame3 
         Height          =   2205
         Left            =   7440
         TabIndex        =   41
         Top             =   165
         Width           =   3705
         _Version        =   65536
         _ExtentX        =   6535
         _ExtentY        =   3889
         _StockProps     =   14
         Caption         =   "Formulários"
         ForeColor       =   128
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtPreDatado 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   2490
            MaxLength       =   10
            TabIndex        =   57
            Top             =   1630
            Width           =   1125
         End
         Begin VB.TextBox TxtEspecie 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   780
            MaxLength       =   2
            TabIndex        =   55
            Top             =   1630
            Width           =   500
         End
         Begin VB.TextBox TxtBanco 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   90
            MaxLength       =   3
            TabIndex        =   52
            Top             =   1330
            Width           =   500
         End
         Begin VB.TextBox TxtProximo 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   2760
            MaxLength       =   6
            TabIndex        =   61
            Top             =   1900
            Width           =   850
         End
         Begin VB.TextBox TxtEmissao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   780
            MaxLength       =   10
            TabIndex        =   59
            Top             =   1900
            Width           =   1125
         End
         Begin Threed.SSOption OptBanespa 
            Height          =   180
            Left            =   90
            TabIndex        =   42
            Top             =   200
            Width           =   1600
            _Version        =   65536
            _ExtentX        =   2822
            _ExtentY        =   317
            _StockProps     =   78
            Caption         =   "SANTANDER"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSOption OptBradesco 
            Height          =   180
            Left            =   90
            TabIndex        =   43
            Top             =   380
            Width           =   1600
            _Version        =   65536
            _ExtentX        =   2822
            _ExtentY        =   317
            _StockProps     =   78
            Caption         =   "BRADESCO"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptNcNb 
            Height          =   180
            Left            =   90
            TabIndex        =   46
            Top             =   950
            Width           =   1605
            _Version        =   65536
            _ExtentX        =   2831
            _ExtentY        =   317
            _StockProps     =   78
            Caption         =   "NCNB"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptMercantil 
            Height          =   180
            Left            =   1800
            TabIndex        =   47
            Top             =   200
            Width           =   1605
            _Version        =   65536
            _ExtentX        =   2831
            _ExtentY        =   317
            _StockProps     =   78
            Caption         =   "MERCANTIL"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptCaixaPgto 
            Height          =   180
            Left            =   1800
            TabIndex        =   50
            Top             =   750
            Width           =   1725
            _Version        =   65536
            _ExtentX        =   3043
            _ExtentY        =   317
            _StockProps     =   78
            Caption         =   "CAIXA PAGAMENTO"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptBrasilCanhoto 
            Height          =   180
            Left            =   90
            TabIndex        =   44
            Top             =   570
            Width           =   1605
            _Version        =   65536
            _ExtentX        =   2831
            _ExtentY        =   317
            _StockProps     =   78
            Caption         =   "BRASIL CANHOTO"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptHsbc 
            Height          =   180
            Left            =   90
            TabIndex        =   45
            Top             =   750
            Width           =   1600
            _Version        =   65536
            _ExtentX        =   2822
            _ExtentY        =   317
            _StockProps     =   78
            Caption         =   "HSBC"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptBancoob 
            Height          =   180
            Left            =   1800
            TabIndex        =   48
            Top             =   380
            Width           =   1605
            _Version        =   65536
            _ExtentX        =   2831
            _ExtentY        =   317
            _StockProps     =   78
            Caption         =   "BANCOOB"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptItau 
            Height          =   180
            Left            =   1800
            TabIndex        =   49
            Top             =   570
            Width           =   1605
            _Version        =   65536
            _ExtentX        =   2831
            _ExtentY        =   317
            _StockProps     =   78
            Caption         =   "ITAÚ"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Pré-Datado :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   1600
            TabIndex        =   56
            Top             =   1630
            Width           =   795
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "&Espécie :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   90
            TabIndex        =   54
            Top             =   1630
            Width           =   585
         End
         Begin VB.Label LblBanco 
            AutoSize        =   -1  'True
            Caption         =   "&Banco Financeiro :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   90
            TabIndex        =   51
            Top             =   1150
            Width           =   1170
         End
         Begin VB.Label LblBancoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   585
            TabIndex        =   53
            Top             =   1330
            Width           =   3010
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Prox.Num.:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   1950
            TabIndex        =   60
            Top             =   1905
            Width           =   720
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Emissão:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   90
            TabIndex        =   58
            Top             =   1905
            Width           =   585
         End
      End
   End
   Begin Threed.SSFrame SSFrame2 
      Height          =   2535
      Left            =   5730
      TabIndex        =   65
      Top             =   2550
      Width           =   5595
      _Version        =   65536
      _ExtentX        =   9869
      _ExtentY        =   4471
      _StockProps     =   14
      Caption         =   "Emissão de Cheques"
      ForeColor       =   128
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.TextBox TxtValor 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4050
         TabIndex        =   70
         Top             =   2130
         Width           =   1425
      End
      Begin VB.ListBox ListaVinculo 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1530
         Left            =   120
         TabIndex        =   66
         Top             =   300
         Width           =   5390
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Valor do Cheque:"
         Height          =   210
         Left            =   2520
         TabIndex        =   69
         Top             =   2190
         Width           =   1260
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Total:"
         ForeColor       =   &H00000080&
         Height          =   210
         Left            =   60
         TabIndex        =   67
         Top             =   2190
         Width           =   390
      End
      Begin VB.Label LblTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FF8080&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   600
         TabIndex        =   68
         Top             =   2160
         Width           =   1755
      End
   End
End
Attribute VB_Name = "FrmCapRelCheque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Banco As String
Dim Lista As String
Dim BarraOk As Boolean
Dim Emissao As String
Private Sub ChkGravar_Click()
   If ChkGravar.Value = 1 Then
      CmdImpOK.Caption = "&Imprimir e Baixar"
   Else
      CmdImpOK.Caption = "&Imprimir S/Baixar"
   End If
End Sub
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    'AjustaPagamentoVrCheque
    Open "C:\LINNER\PRINTER.BAT" For Output As #100
    Print #100, "@Echo Off"
    Print #100, "Type C:\Linner\Video >Prn"
    Print #100, "Del C:\Linner\Video*.*"
    Close #100
    On Error Resume Next
    CmdTodos.Visible = False
    '****************************************************************************************************************************
    '********************************************* PROCESSO *********************************************************************
    '****************************************************************************************************************************
    TxtProcIni = "000001-01"
    TxtProcFin = "999999-99"
    '****************************************************************************************************************************
    '********************************************* ENTRADA **********************************************************************
    '****************************************************************************************************************************
    TxtEntradaIni = "01/01/2000"
    TxtEntradaFin = Format(Date, "DD/MM/YYYY")
    '****************************************************************************************************************************
    '********************************************* FORNECEDOR *******************************************************************
    '****************************************************************************************************************************
    TxtForIni = "00001-9"
    SQL = "SELECT Max(Codigo) FROM CadFornecedor"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtForFin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* Relatorio ***************************************************************************
    '****************************************************************************************************************************
    TxtRelatorioIni = "000000"
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Relatorio) FROM CapProcesso"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Pagar"))

    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRelatorioFin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* BANCO ************************************************************************
    '****************************************************************************************************************************
    TxtBancoIni = "000"
    '****************************************************************************************************************************
    SQL = "SELECT Max(Codigo) FROM CadBanco"
    SQL = SQL + Vinculo_GrupoEmpresa("WHERE", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtBancoFin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* BARRALOTE ********************************************************************
    '****************************************************************************************************************************
    TxtBarraLoteIni = "000000"
    '****************************************************************************************************************************
    TxtBarraLoteFin = "999999"
    '****************************************************************************************************************************
    '*********************************************   ORIGEM   *******************************************************************
    '****************************************************************************************************************************
    TxtOrigemIni = "01"
    TxtOrigemFin = "99"
    '****************************************************************************************************************************
    '********************************************* PROGRAMACAO ******************************************************************
    '****************************************************************************************************************************
    TxtProgramacaoIni = "01/01/2000"
    TxtProgramacaoFin = "31/12/2099"
    '****************************************************************************************************************************
    TxtEspecie = "CH"
    '****************************************************************************************************************************
    BarraOk = False
    CmdBarra.Picture = Image1.Picture
    CmdBarra.ToolTipText = "Ativar Seleção"
    TxtBarraBusca.Enabled = False
    '****************************************************************************************************************************
    ChkRelatorio.Value = 0
    LblRel.Visible = False
    LblRelA.Visible = False
    TxtRelatorioIni.Visible = False
    TxtRelatorioFin.Visible = False
End Sub
Private Sub Liberar_OK()
    If TxtProcIni = "" Then CmdSelOK.Enabled = False: TxtProcIni.SetFocus: Exit Sub
    If TxtProcFin = "" Then CmdSelOK.Enabled = False: TxtProcFin.SetFocus: Exit Sub
    If TxtForIni = "" Then CmdSelOK.Enabled = False: TxtForIni.SetFocus: Exit Sub
    If TxtForFin = "" Then CmdSelOK.Enabled = False: TxtForFin.SetFocus: Exit Sub
    If ChkRelatorio.Value = 1 Then
        If TxtRelatorioIni = "" Then CmdSelOK.Enabled = False: TxtRelatorioIni.SetFocus: Exit Sub
        If TxtRelatorioFin = "" Then CmdSelOK.Enabled = False: TxtRelatorioFin.SetFocus: Exit Sub
    End If
    If TxtBancoIni = "" Then CmdSelOK.Enabled = False: TxtBancoIni.SetFocus: Exit Sub
    If TxtBancoFin = "" Then CmdSelOK.Enabled = False: TxtBancoFin.SetFocus: Exit Sub
    If TxtOrigemIni = "" Then CmdSelOK.Enabled = False: TxtOrigemIni.SetFocus: Exit Sub
    If TxtOrigemFin = "" Then CmdSelOK.Enabled = False: TxtOrigemFin.SetFocus: Exit Sub
    If TxtProgramacaoIni = "" Then CmdSelOK.Enabled = False: TxtProgramacaoIni.SetFocus: Exit Sub
    If TxtProgramacaoFin = "" Then CmdSelOK.Enabled = False: TxtProgramacaoFin.SetFocus: Exit Sub
    CmdSelOK.Enabled = True
End Sub
Private Sub CmdSelOK_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdBarra.Picture = Image1.Picture
    CmdBarra.ToolTipText = "Ativar Seleção"
    TxtBarraBusca.Enabled = False
    TxtBarraBusca = ""
    BarraOk = False
    '****************************************************************************************************************************
    TxtValor = ""
    TxtFavorecido = ""
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " CapProcesso.Processo AS Processo, " + Chr(13)
    SQL = SQL + " CadFornecedor.Razao AS NomeFornecedor, " + Chr(13)
    SQL = SQL + " CapProcesso.Programacao AS Programacao, " + Chr(13)
    SQL = SQL + " CapProcesso.VlrProcesso AS VlrProcesso, " + Chr(13)
    SQL = SQL + " CapProcesso.VlrJuros AS VlrJuros, " + Chr(13)
    SQL = SQL + " CapProcesso.VlrDesconto AS VlrDesconto " + Chr(13)
    SQL = SQL + " FROM CapProcesso, CadFornecedor" + Chr(13)
    SQL = SQL + " WHERE CadFornecedor.Codigo = CapProcesso.Fornecedor" + Chr(13)
    SQL = SQL + " AND CapProcesso.Empresa = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Pagar")) + " AND " + Chr(13)
    SQL = SQL + "CapProcesso.Processo BETWEEN " + AspTip + TxtProcIni + AspTip + " AND " + AspTip + TxtProcFin + AspTip + " AND " + Chr(13)
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEntradaIni: Mascara
    DtIni = MascRetSql
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEntradaFin: Mascara
    DtFin = MascRetSql
    SQL = SQL + "CapProcesso.Entrada BETWEEN " + DtIni + " AND " + DtFin + " AND " + Chr(13)
    SQL = SQL + "CapProcesso.Fornecedor BETWEEN " + AspTip + TxtForIni + AspTip + " AND " + AspTip + TxtForFin + AspTip + " AND " + Chr(13)
    If ChkRelatorio.Value = 1 Then
        SQL = SQL + "CapProcesso.Relatorio BETWEEN " + AspTip + TxtRelatorioIni + AspTip + " AND " + AspTip + TxtRelatorioFin + AspTip + " AND " + Chr(13)
    End If
    SQL = SQL + "CapProcesso.Banco BETWEEN " + AspTip + TxtBancoIni + AspTip + " AND " + AspTip + TxtBancoFin + AspTip + " AND " + Chr(13)
    SQL = SQL + "CapProcesso.Origem BETWEEN " + TxtOrigemIni + " AND " + TxtOrigemFin + Chr(13) + " AND "
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtProgramacaoIni: Mascara
    DtIni = MascRetSql
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtProgramacaoFin: Mascara
    DtFin = MascRetSql
    SQL = SQL + "CapProcesso.Programacao BETWEEN " + DtIni + " AND " + DtFin + Chr(13)
    SQL = SQL + " AND CapProcesso.PagamentoFlag = " + MSqlStr("00000000")
    SQL = SQL + " ORDER BY " + Chr(13)
    If OptClassificacao(0).Value = True Then
        SQL = SQL + "CapProcesso.Processo, CapProcesso.Vencimento"
    End If
    If OptClassificacao(1).Value = True Then
        SQL = SQL + "CadFornecedor.Razao , CapProcesso.Vencimento, CapProcesso.Processo"
    End If
    If OptClassificacao(2).Value = True Then
        SQL = SQL + "CapProcesso.Relatorio, CapProcesso.Vencimento, CapProcesso.Processo"
    End If
    If OptClassificacao(3).Value = True Then
        SQL = SQL + "CapProcesso.Banco, CapProcesso.Vencimento, CapProcesso.Processo"
    End If
    If OptClassificacao(4).Value = True Then
        SQL = SQL + "CapProcesso.Vencimento, CapProcesso.Processo"
    End If
    If OptClassificacao(5).Value = True Then
        SQL = SQL + "CapProcesso.Programacao, CapProcesso.Processo"
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaSelecao.Clear
    LblBco.Caption = ""
    ListaVinculo.Clear
    If TblCons.EOF Then
        MsgBox "Não existe registro para este filtro ...", vbExclamation, "Atenção ..."
        TxtProcIni.SetFocus
        Screen.MousePointer = 0
        Exit Sub
    End If
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        Cpo = TblCons("Processo") + "-" + Left(TblCons("NomeFornecedor") + Space(20), 20)
        Cpo = Cpo + " " + Format(CDate(TblCons("Programacao")), "DDMMYY")
        If Not IsNull(TblCons("VlrJuros")) Then Juros = TblCons("VlrJuros") Else Juros = 0
        If Not IsNull(TblCons("VlrDesconto")) Then Desconto = TblCons("VlrDesconto") Else Desconto = 0
        Liquido = CStr(TblCons("VlrProcesso") - Desconto + Juros)
        MascMsg = "Nao": MascTip = "9999999#.##": MascCpo = Liquido: Mascara
        Cpo = Cpo + MascRet
        ListaSelecao.AddItem (Cpo)
        TblCons.MoveNext
    Wend
    Screen.MousePointer = 0
    Set TblCons = Nothing
    ListaSelecao.SetFocus
End Sub
Private Sub ChkRelatorio_Click()
    If ChkRelatorio.Value = 0 Then
        LblRel.Visible = False
        LblRelA.Visible = False
        TxtRelatorioIni.Visible = False
        TxtRelatorioFin.Visible = False
    Else
        LblRel.Visible = True
        LblRelA.Visible = True
        TxtRelatorioIni.Visible = True
        TxtRelatorioFin.Visible = True
    End If
End Sub
Private Sub CmdSelCancel_Click()
    ListaSelecao.Clear
    LblBco.Caption = ""
    ListaVinculo.Clear
    TxtProcIni.SetFocus
    ChkConcatenar.Value = 0
End Sub
Private Sub OptClassificacao_Click(Index As Integer)
    If ChkConcatenar.Value = 1 Then
        OptClassificacao(1).Value = True ' Fornecedor
    End If
End Sub
Private Sub OptClassificacao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
End Sub
Private Sub ChkConcatenar_Click()
    If ChkConcatenar.Value = 1 Then
        OptClassificacao(1).Value = True ' Fornecedor
        CmdTodos.Visible = True
    Else
        CmdTodos.Visible = False
    End If
End Sub

Private Sub TxtProcIni_GotFocus()
    TxtProcIni.SelStart = 0
    TxtProcIni.SelLength = Len(TxtProcIni)
End Sub
Private Sub TxtProcIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProcIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtProcIni_LostFocus()
    If TxtProcIni <> "" Then
        MascTip = "######-##": MascCpo = TxtProcIni: Mascara: TxtProcIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtProcFin_GotFocus()
    TxtProcFin.SelStart = 0
    TxtProcFin.SelLength = Len(TxtProcFin)
End Sub
Private Sub TxtProcFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProcFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtProcFin_LostFocus()
    If TxtProcFin <> "" Then
        MascTip = "######-##": MascCpo = TxtProcFin: Mascara: TxtProcFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtEntradaIni_GotFocus()
    TxtEntradaIni.SelStart = 0
    TxtEntradaIni.SelLength = Len(TxtEntradaIni)
End Sub
Private Sub TxtEntradaIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntradaIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEntradaIni_LostFocus()
    If TxtEntradaIni <> "" Then
        Set Foco = TxtEntradaIni
        MascTip = "##/##/####": MascCpo = TxtEntradaIni: Mascara: TxtEntradaIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtEntradaFin_GotFocus()
    TxtEntradaFin.SelStart = 0
    TxtEntradaFin.SelLength = Len(TxtEntradaFin)
End Sub
Private Sub TxtEntradaFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntradaFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEntradaFin_LostFocus()
    If TxtEntradaFin <> "" Then
        Set Foco = TxtEntradaFin
        MascTip = "##/##/####": MascCpo = TxtEntradaFin: Mascara: TxtEntradaFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtForIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtForIni.SelStart = 0
    TxtForIni.SelLength = Len(TxtForIni)
End Sub
Private Sub TxtForIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        FocoPoint = True
        Set Foco = Me.TxtForIni
        FrmGridCadFornecedor.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtForIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtForIni_LostFocus()
    MensStatusBar ""
    If TxtForIni <> "" Then
        MascTip = "#####-#": MascCpo = TxtForIni: Mascara: TxtForIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtForFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtForFin.SelStart = 0
    TxtForFin.SelLength = Len(TxtForFin)
End Sub
Private Sub TxtForFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        FocoPoint = True
        Set Foco = Me.TxtForFin
        FrmGridCadFornecedor.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtForFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtForFin_LostFocus()
    MensStatusBar ""
    If TxtForFin <> "" Then
        MascTip = "#####-#": MascCpo = TxtForFin: Mascara: TxtForFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtRelatorioIni_GotFocus()
    TxtRelatorioIni.SelStart = 0
    TxtRelatorioIni.SelLength = Len(TxtRelatorioIni)
End Sub
Private Sub TxtRelatorioIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRelatorioIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRelatorioIni_LostFocus()
    If Len(TxtRelatorioIni) <> 0 Then
        MascTip = "######": MascCpo = TxtRelatorioIni: Mascara: TxtRelatorioIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtRelatorioFin_GotFocus()
    TxtRelatorioFin.SelStart = 0
    TxtRelatorioFin.SelLength = Len(TxtRelatorioFin)
End Sub
Private Sub TxtRelatorioFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRelatorioFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRelatorioFin_LostFocus()
    If Len(TxtRelatorioFin) <> 0 Then
        MascTip = "######": MascCpo = TxtRelatorioFin: Mascara: TxtRelatorioFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtBancoIni_GotFocus()
    TxtBancoIni.SelStart = 0
    TxtBancoIni.SelLength = Len(TxtBancoIni)
End Sub
Private Sub TxtBancoIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBancoIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtBancoIni_LostFocus()
    If TxtBancoIni <> "" Then
        MascTip = "###": MascCpo = TxtBancoIni: Mascara: TxtBancoIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtBancoFin_GotFocus()
    TxtBancoFin.SelStart = 0
    TxtBancoFin.SelLength = Len(TxtBancoFin)
End Sub
Private Sub TxtBancoFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBancoFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtBancoFin_LostFocus()
    If TxtBancoFin <> "" Then
        MascTip = "###": MascCpo = TxtBancoFin: Mascara: TxtBancoFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtOrigemIni_GotFocus()
    TxtOrigemIni.SelStart = 0
    TxtOrigemIni.SelLength = Len(TxtOrigemIni)
End Sub
Private Sub TxtOrigemIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOrigemIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtOrigemIni_LostFocus()
    If TxtOrigemIni <> "" Then
        Set Foco = TxtOrigemIni
        MascTip = "##": MascCpo = TxtOrigemIni: Mascara: TxtOrigemIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtOrigemFin_GotFocus()
    TxtOrigemFin.SelStart = 0
    TxtOrigemFin.SelLength = Len(TxtOrigemFin)
End Sub
Private Sub TxtOrigemFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOrigemFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtOrigemFin_LostFocus()
    If TxtOrigemFin <> "" Then
        Set Foco = TxtOrigemFin
        MascTip = "##": MascCpo = TxtOrigemFin: Mascara: TxtOrigemFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtProgramacaoIni_GotFocus()
    TxtProgramacaoIni.SelStart = 0
    TxtProgramacaoIni.SelLength = Len(TxtProgramacaoIni)
End Sub
Private Sub TxtProgramacaoIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProgramacaoIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtProgramacaoIni_LostFocus()
    If TxtProgramacaoIni <> "" Then
        Set Foco = TxtProgramacaoIni
        MascTip = "##/##/####": MascCpo = TxtProgramacaoIni: Mascara: TxtProgramacaoIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtProgramacaoFin_GotFocus()
    TxtProgramacaoFin.SelStart = 0
    TxtProgramacaoFin.SelLength = Len(TxtProgramacaoFin)
End Sub
Private Sub TxtProgramacaoFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProgramacaoFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtProgramacaoFin_LostFocus()
    If TxtProgramacaoFin <> "" Then
        Set Foco = TxtProgramacaoFin
        MascTip = "##/##/####": MascCpo = TxtProgramacaoFin: Mascara: TxtProgramacaoFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub OptBanespa_Click(Value As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus
    TxtEspecie = "CH"
    TxtProximo.Enabled = True
End Sub
Private Sub OptBradesco_Click(Value As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus
    TxtEspecie = "CH"
    TxtProximo.Enabled = True
End Sub
Private Sub OptBrasilCanhoto_Click(Value As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus
    TxtEspecie = "CH"
    TxtProximo.Enabled = True
End Sub
Private Sub OptNcNb_Click(Value As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus
    TxtEspecie = "CH"
    TxtProximo.Enabled = True
End Sub
Private Sub OptMercantil_Click(Value As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus
    TxtEspecie = "CH"
    TxtProximo.Enabled = True
End Sub
Private Sub OptHSBC_Click(Value As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus
    TxtEspecie = "CH"
    TxtProximo.Enabled = True
End Sub
Private Sub OptItau_Click(Value As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus
    TxtEspecie = "CH"
    TxtProximo.Enabled = True
End Sub
Private Sub OptBancoob_Click(Value As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus
    TxtEspecie = "CH"
    TxtProximo.Enabled = True
End Sub
Private Sub OptCaixaPgto_Click(Value As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSelOK.SetFocus
    TxtEspecie = "CX"
    TxtProximo.Enabled = True
    If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
    SQL = "SELECT MAX(PagamentoDocumento) FROM CapProcesso WHERE Empresa = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Pagar")) + " AND PagamentoBanco = " + MSqlStr(TxtBanco)
    Set TblConsMax = AbreTabela.SqlSELECT(SQL)
    TxtProximo = MFormat(TblConsMax(0) + 1, "######")
    Set TblConsMax = Nothing
    
End Sub
Private Sub TxtCodIni_GotFocus()
    TxtCodIni.SelStart = 0
    TxtCodIni.SelLength = Len(TxtCodIni)
End Sub
Private Sub TxtCodIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodIni_LostFocus()
    If TxtCodIni <> "" Then
        MascTip = "####": MascCpo = TxtCodIni: Mascara: TxtCodIni = MascRet
    End If
End Sub
Private Sub TxtCodFim_GotFocus()
    TxtCodFim.SelStart = 0
    TxtCodFim.SelLength = Len(TxtCodFim)
End Sub
Private Sub TxtCodFim_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodFim_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodFim_LostFocus()
    If TxtCodFim <> "" Then
        MascTip = "####": MascCpo = TxtCodFim: Mascara: TxtCodFim = MascRet
    End If
End Sub
Private Sub TxtNumero_GotFocus()
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtNumero_LostFocus()
    If TxtNumero <> "" Then
        MascTip = "######": MascCpo = TxtNumero: Mascara: TxtNumero = MascRet
    Else
        TxtNumero.SetFocus
    End If
End Sub
Private Sub ListaSelecao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: ListaSelecao_DblClick
End Sub
Private Sub ListaSelecao_Click()
    ListaDad = ListaSelecao.List(ListaSelecao.ListIndex)
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " CadFornecedor.OpBanco AS OpBanco," + Chr(13)
    SQL = SQL + " CadFornecedor.OpAgencia AS OpAgencia," + Chr(13)
    SQL = SQL + " CadFornecedor.OpConta AS OpConta" + Chr(13)
    SQL = SQL + " FROM CapProcesso, CadFornecedor"
    SQL = SQL + " WHERE CadFornecedor.Codigo = CapProcesso.Fornecedor" + Chr(13)
    SQL = SQL + " AND CapProcesso.Processo =" + MSqlStr(Left(ListaDad, 9))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblBco.Caption = "BCO:" + MNull(TblCons("OpBanco")) + " AG : " + MNull(TblCons("OpBanco")) + " CT : " + MNull(TblCons("OpConta"))
    End If
    Set TblCons = Nothing
End Sub
Private Sub ListaSelecao_DblClick()
    If ChkConcatenar.Value = 0 And ListaVinculo.ListCount > 0 Then
        TxtValor.SetFocus
        Exit Sub
    End If
    ListaPosicao = ListaSelecao.ListIndex - 1
    Lista = ListaSelecao
    ListaVinculo.AddItem (Lista)
    Total
    If Lista = "" Then Exit Sub
    If ListaPosicao >= ListaSelecao.ListCount - 1 Then ListaPosicao = ListaSelecao.ListCount - 1
    ListaSelecao.RemoveItem (ListaSelecao.ListIndex)
    ListaSelecao.ListIndex = ListaPosicao
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " CadFornecedor.Nome AS NomeFornecedor," + Chr(13)
    SQL = SQL + " CadFornecedor.Razao AS RazaoFornecedor" + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + " CapProcesso, CadFornecedor"
    SQL = SQL + " WHERE"
    SQL = SQL + " CadFornecedor.Codigo = CapProcesso.Fornecedor" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + "CapProcesso.Processo =" + MSqlStr(Left(Lista, 9))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtFavorecido = TblCons("RazaoFornecedor")
    Set TblCons = Nothing
    If ChkConcatenar.Value = 0 Then
        TxtValor.SetFocus
    End If
End Sub
Private Sub CmdTodos_Click()
    If ChkConcatenar.Value = 0 Then Exit Sub
    For A = 0 To ListaSelecao.ListCount - 1
        ListaVinculo.AddItem (ListaSelecao.List(A))
    Next A
    ListaSelecao.Clear
    LblBco.Caption = ""
    Total
End Sub
Private Sub ListaVinculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: ListaVinculo_DblClick
End Sub
Private Sub ListaVinculo_DblClick()
    ListaPosicao = ListaVinculo.ListIndex - 1
    Lista = ListaVinculo
    ListaSelecao.AddItem (Lista)
    If Lista = "" Then Exit Sub
    If ListaPosicao >= ListaVinculo.ListCount - 1 Then ListaPosicao = ListaVinculo.ListCount - 1
    ListaVinculo.RemoveItem (ListaVinculo.ListIndex)
    ListaVinculo.ListIndex = ListaPosicao
    Total
End Sub
Private Sub Total()
    VrTotal = 0
    For A = 0 To ListaVinculo.ListCount - 1
        VrTotal = VrTotal + Val(Mid(ListaVinculo.List(A), 38))
    Next A
    MascTip = "99999999999#,##": MascCpo = VrTotal: Mascara
    LblTotal = MascRet
    MascTip = "99999999999#,##": MascCpo = VrTotal: Mascara
    TxtValor = MascRet
End Sub
Private Sub TxtEspecie_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEspecie.SelStart = 0
    TxtEspecie.SelLength = Len(TxtEspecie)
    TxtEspecie.BackColor = &H80000016
End Sub
Private Sub TxtEspecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEspecie = ""
        FocoPoint = True
        Set Foco = Me.TxtEspecie
        FrmGridCobDocTipo.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"

End Sub
Private Sub TxtEspecie_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEspecie_LostFocus()
    If TxtEspecie = "" Then Exit Sub
    TxtEspecie.BackColor = &H80000005
    MensStatusBar ""
    SQL = "SELECT Codigo FROM CobDocTipo WHERE Codigo = " + MSqlStr(TxtEspecie)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
       MsgBox "ESPÉCIE [" + TxtEspecie + "] NÃO CADASTRADO", vbExclamation, "Atenção ..."
       TxtEspecie.SetFocus
    End If
    Set TblCons = Nothing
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
        Set Foco = Me.TxtBanco
        FrmGridCadBanco.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBanco_KeyPress(KeyAscii As Integer)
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
        If OptCaixaPgto.Value = True Then
            SQL = "SELECT MAX(PagamentoDocumento) FROM CapProcesso WHERE Empresa = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Pagar")) + " AND PagamentoBanco = " + MSqlStr(TxtBanco)
            Set TblConsMax = AbreTabela.SqlSELECT(SQL)
            TxtProximo = MFormat(TblConsMax(0) + 1, "######")
    SQL = "SELECT * FROM CadBanco WHERE Codigo = " + MSqlStr(TxtBanco)
    If TxtBanco <> "000" Then SQL = SQL + Vinculo_GrupoEmpresa("AND", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
            Set TblConsMax = Nothing
        End If
    Else
        LblBancoDescricao.Caption = ""
        If TxtBanco <> "" Then
            MsgBox "NÃO CADASTRADO OU VÁLIDO PARA ESTA EMPRESA", vbExclamation, "Atenção ..."
            TxtBanco.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEntrada_GotFocus()
    If TxtEntrada = "" Then TxtEntrada = TblWorkEmp("Data")
    TxtEntrada.SelStart = 0
    TxtEntrada.SelLength = Len(TxtEntrada)
End Sub
Private Sub TxtEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEntrada_LostFocus()
    If TxtEntrada <> "" Then
        Set Foco = TxtEntrada
        MascTip = "##/##/####": MascCpo = TxtEntrada: Mascara: TxtEntrada = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtEmissao_GotFocus()
    If TxtEmissao = "" Then TxtEmissao = TblWorkEmp("Data")
    TxtEmissao.SelStart = 0
    TxtEmissao.SelLength = Len(TxtEmissao)
End Sub
Private Sub TxtEmissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEmissao_LostFocus()
    If TxtEmissao <> "" Then
        Set Foco = TxtEmissao
        MascTip = "##/##/####": MascCpo = TxtEmissao: Mascara: TxtEmissao = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtPreDatado_GotFocus()
    If TxtPreDatado = "" Then TxtPreDatado = TblWorkEmp("Data")
    TxtPreDatado.SelStart = 0
    TxtPreDatado.SelLength = Len(TxtPreDatado)
End Sub
Private Sub TxtPreDatado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPreDatado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPreDatado_LostFocus()
    If TxtPreDatado <> "" Then
        Set Foco = TxtPreDatado
        MascTip = "##/##/####": MascCpo = TxtPreDatado: Mascara: TxtPreDatado = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtProximo_GotFocus()
    TxtProximo.SelStart = 0
    TxtProximo.SelLength = Len(TxtProximo)
End Sub
Private Sub TxtProximo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProximo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtValor.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtProximo_LostFocus()
    If TxtProximo <> "" Then
        MascTip = "######": MascCpo = TxtProximo: Mascara: TxtProximo = MascRet
    End If
End Sub
Private Sub TxtValor_GotFocus()
    TxtValor.SelStart = 0
    TxtValor.SelLength = Len(TxtValor)
End Sub
Private Sub TxtValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtValor_LostFocus()
    If TxtValor <> "" Then
        MascTip = "999999999#,##": MascCpo = TxtValor: Mascara: TxtValor = MascRet
        MascTip = "999999999#,##": MascCpo = LblTotal: Mascara: LblTotal = MascRet
        If CDbl(TxtValor) > CDbl(LblTotal) And ChkConcatenar.Value = 1 Then
            MsgBox "Se houver necessidade de destacar Juros para apenas" + Chr(13) + "um Processo não faça-os concatenado..." + Chr(13) + Chr(13) + "Pois desta forma os Juros serão distribuidos proporcional", vbExclamation, "Atenção ..."
        End If
    End If
End Sub
Private Sub TxtFavorecido_GotFocus()
    TxtFavorecido.SelStart = 0
    TxtFavorecido.SelLength = Len(TxtFavorecido)
End Sub
Private Sub TxtFavorecido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFavorecido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdSair_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub ChkImpCh_Click()
    If ChkImpCh.Value = 1 Then
        CmdImpOK.Caption = "&Imprimir e Baixar"
    Else
        CmdImpOK.Caption = "&Baixar S/Imprimir"
    End If
End Sub
Private Sub CmdImpOK_Click()
   '****************************************************************************************************************************
    If MVal(TxtValor) = 0 Then Exit Sub
    '****************************************************************************************************************************
    If MVal(TxtValor) > MVal(LblTotal) Then
        Msg = MsgBox("Deseja Baixar os documentos com JUROS proporcionais ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbNo Then Exit Sub
    End If
    '****************************************************************************************************************************
    If MVal(TxtValor) < MVal(LblTotal) Then
        Msg = MsgBox("Deseja Baixar os documentos com DESCONTOS proporcionais ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbNo Then Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM FinMovimento "
    SQL = SQL + " WHERE Documento = " + MSqlStr(TxtProximo + "-" + TxtEspecie)
    SQL = SQL + " AND Data = " + MSqlDat(TxtEmissao)
    SQL = SQL + " AND Banco = " + MSqlStr(TxtBanco)
    Set TblConsFin = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsFin.EOF) Then
        MsgBox "Já Existe este Documento no Financeiro" + Chr(13) + Chr(13) + "               Registro : " + TblConsFin("Registro") + Chr(13) + Chr(13) + "Impossível Baixar com o Mesmo Numero nesta Data", vbCritical, "Atenção ..."
        TxtBanco.SetFocus
        Exit Sub
    End If
    '--------------------------------------------------------------------------------
    If TxtBanco = "" Or Val(TxtBanco) = 0 Then TxtBanco.SetFocus: Exit Sub
    If TxtEmissao = "" Or Val(TxtEmissao) = 0 Then TxtEmissao.SetFocus: Exit Sub
    If TxtPreDatado = "" Or Val(TxtPreDatado) = 0 Then TxtPreDatado.SetFocus: Exit Sub
    If TxtProximo = "" Or Val(TxtProximo) = 0 Then TxtProximo.SetFocus: Exit Sub
    Dim Cpo As String
    Dim CpoTx As String
    Dim CpoIm(999) As String
    Dim CpoQt As Integer
    Dim CpoLn As Integer
    Dim CpoCl As Integer
    Dim CpoTem As String
    Close
    For A = 1 To 999
        ArqCheque = "C:\Linner\Video" + MFormat(A, "###") + ".Txt"
        If Not (ArquivExiste(ArqCheque)) Then Exit For
    Next A
    Close #100
    Open ArqCheque For Output Access Write Shared As #100
    On Error GoTo 0
    '****************************************************************************************************************************
    '********************************************* JATO DE TINTA ****************************************************************
    '****************************************************************************************************************************
    'Print #100, Chr(27) + "E" + Chr(27) + "&l0L" + Chr(27) + "&l1E" + Chr(27) + "&l99F" + Chr(27) + "&l3A";
    'Print #100, Chr(27) + "&l150P";        Linhas no Formulario
    'Print #100, Chr(27) + "(s20H";         Caracter por Polegadas
    'Print #100, Chr(27); "&l12D";          Linhas por polegada
    '****************************************************************************************************************************
    '********************************************* MATRICIAL ********************************************************************
    '****************************************************************************************************************************
    Print #100, Chr(18);
    Print #100, Chr(27); "0";
    '****************************************************************************************************************************
    Numero = TxtProximo
    MascTip = "######": MascCpo = Numero + 1: Mascara: TxtProximo = MascRet
    Emissao = Format(TxtEmissao, "DDMMYYYY")
    Dia = Mid(Emissao, 1, 2)
    If Mid(Emissao, 3, 2) = "01" Then Mes = "JANEIRO"
    If Mid(Emissao, 3, 2) = "02" Then Mes = "FEVEREIRO"
    If Mid(Emissao, 3, 2) = "03" Then Mes = "MARCO"
    If Mid(Emissao, 3, 2) = "04" Then Mes = "ABRIL"
    If Mid(Emissao, 3, 2) = "05" Then Mes = "MAIO"
    If Mid(Emissao, 3, 2) = "06" Then Mes = "JUNHO"
    If Mid(Emissao, 3, 2) = "07" Then Mes = "JULHO"
    If Mid(Emissao, 3, 2) = "08" Then Mes = "AGOSTO"
    If Mid(Emissao, 3, 2) = "09" Then Mes = "SETEMBRO"
    If Mid(Emissao, 3, 2) = "10" Then Mes = "OUTUBRO"
    If Mid(Emissao, 3, 2) = "11" Then Mes = "NOVEMBRO"
    If Mid(Emissao, 3, 2) = "12" Then Mes = "DEZEMBRO"
    Ano = Mid(Emissao, 7, 2)
    MascTip = "9999999999#.##": MascCpo = TxtValor: Mascara
    Valor = Val(MascRet)
    If Valor < 0.5 Then GoTo 1000
    VrExtenso = CStr(Valor): Extenso
    Favorecido = TxtFavorecido
    Banco = TxtBanco
    GoSub Gerar
    If ChkGravar.Value = 0 Then GoTo 1000
    '****************************************************************************************************************************
    '********************************************* GRAVAR BAIXA *****************************************************************
    '****************************************************************************************************************************
    MascTip = "#########.##": MascCpo = LblTotal: Mascara
    VrPagar = Val(MascRet)
    MascTip = "#########.##": MascCpo = TxtValor: Mascara
    VrPago = Val(MascRet)
    Proporcional = VrPago / VrPagar
    '****************************************************************************************************************************
    '********************************************* PROCESSO *********************************************************************
    '****************************************************************************************************************************
    ValorOk = VrPago
    For A = 0 To ListaVinculo.ListCount - 1
        '************************************************************************************************************************
        '***************************************** PROCESSO *********************************************************************
        '************************************************************************************************************************
        Processo = Left(ListaVinculo.List(A), 9)
        SQL = "SELECT Processo, Fornecedor, Entrada, Emissao, Vencimento, Programacao, VlrDocumento, VlrDesconto, VlrJuros, VlrProcesso FROM CapProcesso WHERE Processo = " + AspTip + Processo + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            If Not IsNull(TblCons("VlrJuros")) Then Juros = TblCons("VlrJuros") Else Juros = 0
            If Not IsNull(TblCons("VlrDesconto")) Then Desconto = TblCons("VlrDesconto") Else Desconto = 0
            MascTip = "#########.##": MascCpo = CStr(TblCons("VlrProcesso") - Desconto + Juros): Mascara
            VrlLiquido = MascRet
            SQL = "UPDATE CapProcesso SET "
            SQL = SQL + "PagamentoFavorecido = " + AspTip + TxtFavorecido + AspTip + ", "
            SQL = SQL + "PreDatado =" + MSqlDat(TxtPreDatado) + ","
            SQL = SQL + "PagamentoData =" + MSqlDat(TxtEmissao) + ","
            SQL = SQL + "PagamentoEspecie  = " + AspTip + TxtEspecie + AspTip + ", "
            SQL = SQL + "PagamentoBanco  = " + AspTip + Banco + AspTip + ", "
            SQL = SQL + "Banco  = " + AspTip + Banco + AspTip + ", "
            If A = ListaVinculo.ListCount - 1 Then
                ValorProporcional = ValorOk
            Else
                ValorProporcional = Int(VrlLiquido * Proporcional) / 100
            End If
            ValorOk = ValorOk - ValorProporcional
            '********************************************************************************************************************
            ValorProporcional = Int(ValorProporcional * 100 + 0.5) / 100
            '********************************************************************************************************************
            MascTip = "#########.##": MascCpo = ValorProporcional: Mascara
            SQL = SQL + "PagamentoValor  = " + AspTip + MascRet + AspTip + ", "
            SQL = SQL + "PagamentoDocumento = " + AspTip + Numero + AspTip + ", "
            MascTip = "#########.##": MascCpo = TxtValor: Mascara
            SQL = SQL + "PagamentoVrCheque =" + AspTip + MascRet + AspTip + ", "
            VrExtenso = MascRet: Extenso
            SQL = SQL + "PagamentoExtenso = " + AspTip + ExtensoPuro$ + AspTip
            If ChkRecibo.Value = 1 Then
                SQL = SQL + ", " + "PagamentoRecibo = " + MSqlStr("X")
            End If
            SQL = SQL + " WHERE Processo = " + AspTip + Processo + AspTip
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    Next A
    GoTo 1000
Gerar:
    '****************************************************************************************************************************
    MascTip = "*9.999.99#,##*": MascCpo = Valor: Mascara: Valor = MascRet
    If OptBradesco.Value = True Then
        CpoLn = 1: CpoCl = 37: CpoTx = Numero: GoSub Montar
        CpoLn = 3: CpoCl = 49: CpoTx = Valor: GoSub Montar
        CpoLn = 6: CpoCl = 6: CpoTx = Chr(15) + Left(ExtensoRetorno(1) + Chr(18) + String(90, "*"), 90): GoSub Montar
        CpoLn = 8: CpoCl = 1: CpoTx = Chr(15) + Left(ExtensoRetorno(2) + Chr(18) + String(96, "*"), 96): GoSub Montar
        CpoLn = 10: CpoCl = 1: CpoTx = Favorecido: GoSub Montar
        CpoLn = 12: CpoCl = 41: CpoTx = Dia: GoSub Montar
        CpoLn = 12: CpoCl = 46: CpoTx = Mes: GoSub Montar
        CpoLn = 12: CpoCl = 61: CpoTx = Ano: GoSub Montar
    End If
    If OptBrasilCanhoto.Value = True Then
        CpoLn = 2: CpoCl = 52: CpoTx = Numero: GoSub Montar
        CpoLn = 3: CpoCl = 68: CpoTx = Valor: GoSub Montar
        CpoLn = 6: CpoCl = 28: CpoTx = Chr(15) + Left(ExtensoRetorno(1) + Chr(18) + String(90, "*"), 90): GoSub Montar
        CpoLn = 8: CpoCl = 21: CpoTx = Chr(15) + Left(ExtensoRetorno(2) + Chr(18) + String(96, "*"), 96): GoSub Montar
        CpoLn = 10: CpoCl = 21: CpoTx = Favorecido: GoSub Montar
        CpoLn = 12: CpoCl = 58: CpoTx = Dia: GoSub Montar
        CpoLn = 12: CpoCl = 65: CpoTx = Mes: GoSub Montar
        CpoLn = 12: CpoCl = 78: CpoTx = Ano: GoSub Montar
    End If
    If OptBanespa.Value = True Then
        CpoLn = 1: CpoCl = 35: CpoTx = Numero: GoSub Montar
        CpoLn = 3: CpoCl = 49: CpoTx = Valor: GoSub Montar
        CpoLn = 6: CpoCl = 13: CpoTx = Chr(15) + Left(ExtensoRetorno(1) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 8: CpoCl = 1: CpoTx = Chr(15) + Left(ExtensoRetorno(2) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 9: CpoCl = 1: CpoTx = Favorecido: GoSub Montar
        CpoLn = 11: CpoCl = 43: CpoTx = Dia: GoSub Montar
        CpoLn = 11: CpoCl = 48: CpoTx = Mes: GoSub Montar
        CpoLn = 11: CpoCl = 63: CpoTx = Ano: GoSub Montar
    End If
    If OptBancoob.Value = True Then
        CpoLn = 1: CpoCl = 39: CpoTx = Numero: GoSub Montar
        CpoLn = 3: CpoCl = 46: CpoTx = Valor: GoSub Montar
        CpoLn = 5: CpoCl = 8: CpoTx = Chr(15) + Left(ExtensoRetorno(1) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 7: CpoCl = 1: CpoTx = Chr(15) + Left(ExtensoRetorno(2) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 9: CpoCl = 1: CpoTx = Favorecido: GoSub Montar
        CpoLn = 11: CpoCl = 42: CpoTx = Dia: GoSub Montar
        CpoLn = 11: CpoCl = 48: CpoTx = Mes: GoSub Montar
        CpoLn = 11: CpoCl = 61: CpoTx = Ano: GoSub Montar
    End If
    If OptNcNb.Value = True Then
        CpoLn = 2: CpoCl = 35: CpoTx = Numero: GoSub Montar
        CpoLn = 3: CpoCl = 51: CpoTx = Valor: GoSub Montar
        CpoLn = 5: CpoCl = 8: CpoTx = Chr(15) + Left(ExtensoRetorno(1) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 7: CpoCl = 1: CpoTx = Chr(15) + Left(ExtensoRetorno(2) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 9: CpoCl = 1: CpoTx = Favorecido: GoSub Montar
        CpoLn = 11: CpoCl = 42: CpoTx = Dia: GoSub Montar
        CpoLn = 11: CpoCl = 48: CpoTx = Mes: GoSub Montar
        CpoLn = 11: CpoCl = 61: CpoTx = Ano: GoSub Montar
    End If
    If OptMercantil.Value = True Then
        CpoLn = 1: CpoCl = 38: CpoTx = Numero: GoSub Montar
        CpoLn = 3: CpoCl = 51: CpoTx = Valor: GoSub Montar
        CpoLn = 5: CpoCl = 8: CpoTx = Chr(15) + Left(ExtensoRetorno(1) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 7: CpoCl = 1: CpoTx = Chr(15) + Left(ExtensoRetorno(2) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 9: CpoCl = 1: CpoTx = Favorecido: GoSub Montar
        CpoLn = 11: CpoCl = 42: CpoTx = Dia: GoSub Montar
        CpoLn = 11: CpoCl = 48: CpoTx = Mes: GoSub Montar
        CpoLn = 11: CpoCl = 63: CpoTx = Ano: GoSub Montar
    End If
    If OptHsbc.Value = True Then
        CpoLn = 1: CpoCl = 38: CpoTx = Numero: GoSub Montar
        CpoLn = 3: CpoCl = 49: CpoTx = Valor: GoSub Montar
        CpoLn = 5: CpoCl = 8: CpoTx = Chr(15) + Left(ExtensoRetorno(1) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 7: CpoCl = 1: CpoTx = Chr(15) + Left(ExtensoRetorno(2) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 10: CpoCl = 1: CpoTx = Favorecido: GoSub Montar
        CpoLn = 13: CpoCl = 42: CpoTx = Dia: GoSub Montar
        CpoLn = 13: CpoCl = 48: CpoTx = Mes: GoSub Montar
        CpoLn = 13: CpoCl = 61: CpoTx = Ano: GoSub Montar
    End If
    If OptItau.Value = True Then
        CpoLn = 1: CpoCl = 38: CpoTx = Numero: GoSub Montar
        CpoLn = 3: CpoCl = 49: CpoTx = Valor: GoSub Montar
        CpoLn = 5: CpoCl = 8: CpoTx = Chr(15) + Left(ExtensoRetorno(1) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 7: CpoCl = 1: CpoTx = Chr(15) + Left(ExtensoRetorno(2) + String(90, "*"), 90) + Chr(18): GoSub Montar
        CpoLn = 10: CpoCl = 1: CpoTx = Favorecido: GoSub Montar
        CpoLn = 13: CpoCl = 42: CpoTx = Dia: GoSub Montar
        CpoLn = 13: CpoCl = 48: CpoTx = Mes: GoSub Montar
        CpoLn = 13: CpoCl = 61: CpoTx = Ano: GoSub Montar
    End If
    If OptCaixaPgto.Value = True Then
        MsgBox "Não haverá emissão de cheques ," + Chr(13) + Chr(13) + "Emita o Relatório de Processos Pagos ...", vbExclamation, "Atenção ..."
        Return
    End If
    '****************************************************************************************************************************
    '********************************************* DESCARREGANDO A IMPRESSAO ****************************************************
    '****************************************************************************************************************************
    CpoLnMax = 25: GoSub Imprimir
    '****************************************************************************************************************************
    Return
Montar:
    CpoQt = CpoQt + 1
    CpoLn = CpoLn - 0  'SOB 0 LINHAS
    CpoCl = CpoCl + 0  'MAIS 0 COLUNAS
    CpoIm(CpoQt) = Right$("000" + Mid$(Str$(CpoLn), 2, 3), 3) + Right$("000" + Mid$(Str$(CpoCl), 2, 3), 3) + RTrim$(CpoTx)
    Return
Imprimir:
    CpoLn = CpoLnMax: CpoCl = 1: CpoTx = "--": GoSub Montar
    For AA = 1 To CpoQt - 1
        For BB = AA + 1 To CpoQt
            If CpoIm(AA) > CpoIm(BB) Then
                CpoTem = CpoIm(BB)
                CpoIm(BB) = CpoIm(AA)
                CpoIm(AA) = CpoTem
            End If
        Next BB
    Next AA
    AA = 1
    '****************************************************************************************************************************
    '********************************************* CONFIRGURACAO ****************************************************************
    '****************************************************************************************************************************
    Print #100, Chr(18);
    Print #100, Chr(27); "0";
    '****************************************************************************************************************************
    For ll = 1 To CpoLnMax
        Print #100, "";
100
        If Val(Left(CpoIm(AA), 3)) = ll Then
            Cpo = ""
            For CC = 7 To Len(CpoIm(AA))
                If Mid$(CpoIm(AA), CC, 1) = "Ç" Then Cpo = Cpo + "C": GoTo 110
                If Mid$(CpoIm(AA), CC, 1) = "Ã" Then Cpo = Cpo + "A": GoTo 110
                If Mid$(CpoIm(AA), CC, 1) = "À" Then Cpo = Cpo + "A": GoTo 110
                If Mid$(CpoIm(AA), CC, 1) = "Á" Then Cpo = Cpo + "A": GoTo 110
                If Mid$(CpoIm(AA), CC, 1) = "É" Then Cpo = Cpo + "E": GoTo 110
                If Mid$(CpoIm(AA), CC, 1) = "Í" Then Cpo = Cpo + "I": GoTo 110
                If Mid$(CpoIm(AA), CC, 1) = "Ó" Then Cpo = Cpo + "O": GoTo 110
                If Mid$(CpoIm(AA), CC, 1) = "Õ" Then Cpo = Cpo + "O": GoTo 110
                If Mid$(CpoIm(AA), CC, 1) = "Ú" Then Cpo = Cpo + "U": GoTo 110
                If Mid$(CpoIm(AA), CC, 1) = "Ü" Then Cpo = Cpo + "U": GoTo 110
                Cpo = Cpo + Mid$(CpoIm(AA), CC, 1)
110
            Next CC
            Print #100, Tab(Val(Mid$(CpoIm(AA), 4, 3))); Cpo;
            If AA = CpoQt Then GoTo 200
            AA = AA + 1
            GoTo 100
        End If
        Print #100,
    Next ll
200
    '****************************************************************************************************************************
    '********************************************* ZERAR MATRIZ *****************************************************************
    '****************************************************************************************************************************
    For BB = 1 To 999: CpoIm(BB) = "": Next BB: CpoQt = 0
        '************************************************************************************************************************
        Return
1000
        Print #100, Chr(27); "2";
        Close #100
        If ChkImpCh.Value = 1 Then
            FileCopy ArqCheque, "C:\LINNER\VIDEO"
            RetVal = Shell("C:\LINNER\PRINTER.BAT", 0)
        End If
        Screen.MousePointer = 0
        ListaVinculo.Clear
        TxtValor = ""
        LblTotal = ""
        TxtFavorecido = ""
        ListaSelecao.SetFocus
        Exit Sub
End Sub

Private Sub CmdImpRecibo_Click()
    '****************************************************************************************************************************
    If MVal(TxtValor) = 0 Then Exit Sub
    '****************************************************************************************************************************
    If MVal(TxtValor) > MVal(LblTotal) Then
        Msg = MsgBox("Deseja Baixar os documentos com JUROS proporcionais ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbNo Then Exit Sub
    End If
    '****************************************************************************************************************************
    If MVal(TxtValor) < MVal(LblTotal) Then
        Msg = MsgBox("Deseja Baixar os documentos com DESCONTOS proporcionais ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbNo Then Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Limpando Tabela"
    On Error Resume Next
    SQL = "DROP TABLE " + UsuarioOracle + ".CapProcessoRecibo"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    Me.Caption = "Criando Tabela"
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CapProcessoRecibo (" + Chr(13)
    SQL = SQL + "Processo VARCHAR2(9),"
    SQL = SQL + "Total    NUMBER(16,4),"
    SQL = SQL + "Extenso  VARCHAR2(255))"
    AbreTabela.SqlSELECT (SQL)
    Me.Caption = "Selecionado Processos"
    '****************************************************************************************************************************
    VrExtenso = MStr(LblTotal): Extenso
    '****************************************************************************************************************************
    For A = 0 To ListaVinculo.ListCount - 1
        '************************************************************************************************************************
        '***************************************** PROCESSO *********************************************************************
        '************************************************************************************************************************
        Processo = Left(ListaVinculo.List(A), 9)
        SQL = " INSERT INTO " + UsuarioOracle + ".CapProcessoRecibo (" + Chr(13)
        SQL = SQL + " Processo,Total,Extenso)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + AspTip + Processo + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + MStr(LblTotal) + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + ExtensoPuro$ + AspTip + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Next A
    Me.Caption = "Emitindo Recibo"
    Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CapProcessoRecibo.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Recibos de Processos"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub AjustaPagamentoVrCheque()
    SQL = "SELECT Sum(PagamentoValor) AS Valor, PagamentoEspecie, PagamentoDocumento, PagamentoBanco, PagamentoData FROM CapProcesso "
    SQL = SQL + "WHERE PagamentoFlag <> " + MSqlStr("00000000")
    SQL = SQL + " AND Empresa = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Pagar"))

    SQL = SQL + " GROUP BY PagamentoEspecie, PagamentoDocumento, PagamentoBanco, PagamentoData"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        Me.Caption = CStr(TblCons("PagamentoEspecie") + TblCons("PagamentoDocumento") + TblCons("PagamentoBanco"))
        SQL = "UPDATE CapProcesso SET " + Chr(13)
        MascTip = "#########.##": MascCpo = TblCons("Valor"): Mascara
        SQL = SQL + "PagamentoVrCheque = " + AspTip + MascRet + AspTip + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " PagamentoEspecie = " + AspTip + TblCons("PagamentoEspecie") + AspTip + Chr(13)
        SQL = SQL + " AND PagamentoDocumento = " + AspTip + TblCons("PagamentoDocumento") + AspTip + Chr(13)
        SQL = SQL + " AND PagamentoBanco = " + AspTip + TblCons("PagamentoBanco") + AspTip + Chr(13)
        MascTip = "##/##/####": MascCpo = TblCons("PagamentoData"): Mascara
        SQL = SQL + " AND PagamentoData = " + MascRetSql
        AbreTabela.SqlSELECT (SQL)
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    End
End Sub
Private Sub CmdBarra_Click()
  If ListaSelecao.ListCount = 0 Then
     MsgBox "Faça uma seleção ", vbCritical, "Atenção ..."
     Exit Sub
  End If
  If BarraOk = False Then
    CmdBarra.Picture = Image2.Picture
    CmdBarra.ToolTipText = "Desativar Seleção"
    TxtBarraBusca.Enabled = True
    BarraOk = True
    TxtBarraBusca = ""
    TxtBarraBusca.SetFocus
    Exit Sub
  End If
  If BarraOk = True Then
    CmdBarra.Picture = Image1.Picture
    CmdBarra.ToolTipText = "Ativar Seleção"
    TxtBarraBusca.Enabled = False
    TxtBarraBusca = ""
    BarraOk = False
    Exit Sub
  End If
End Sub
Private Sub TxtBarraBusca_GotFocus()
    TxtBarraBusca.SelStart = 0
    TxtBarraBusca.SelLength = Len(TxtBarraBusca)
    TxtBarraBusca.BackColor = &H80000016
End Sub
Private Sub TxtBarraBusca_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBarraBusca_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBarraBusca_LostFocus()
    TxtBarraBusca.BackColor = &H80000005
    If TxtBarraBusca = "" Then Exit Sub
    BarraDig = TxtBarraBusca
    If Len(Trim(TxtBarraBusca)) <> 44 Then
        TxtBarraBusca = Left(TxtBarraBusca + String(47, "0"), 47)
        '********************************************************************************************************************
        BarraDig = TxtBarraBusca
        '********************************************************************************************************************
        Barra = ""
        Barra = Barra + Mid(TxtBarraBusca, 1, 3)                             ' Banco
        Barra = Barra + Mid(TxtBarraBusca, 4, 1)                             ' Moeda
        Barra = Barra + Mid(TxtBarraBusca, 33, 1)                            ' Dac
        'Fator = CDate(Format(CDate(TxtVencimento), "DD/MM/YYYY")) - CDate(Format(CDate("07/10/1997"), "DD/MM/YYYY"))
        '********************************************************************************************************************
        '************************************* MASCTIP = "": MASCCPO = FATOR: MASCARA ***************************************
        '********************************************************************************************************************
        'BARRA = BARRA + MascRet                                          Fator
        '********************************************************************************************************************
        '************************************* MASCTIP = "": MASCCPO = TXTVLRPROCESSO: MASCARA ******************************
        '********************************************************************************************************************
        'BARRA = BARRA + MascRet                                             ' Valor
        Barra = Barra + Mid(TxtBarraBusca, 34, 4)                            ' Fator
        Barra = Barra + Mid(TxtBarraBusca, 38, 10)                           ' Valor
        Barra = Barra + Mid(TxtBarraBusca, 5, 4)                             ' Agencia
        Barra = Barra + Mid(TxtBarraBusca, 9, 1) + Mid(TxtBarraBusca, 11, 1) ' Carteira
        Barra = Barra + Mid(TxtBarraBusca, 12, 9) + Mid(TxtBarraBusca, 22, 2) ' Nosso Numero
        Barra = Barra + Mid(TxtBarraBusca, 24, 8)                            ' Conta
        TxtBarraBusca = Barra
    End If
    GoSub CalculaDac
    If Mid(TxtBarraBusca, 5, 1) <> CStr(Dac) Then
        MsgBox "CODIGO DE BARRA ERRADO", vbCritical, "Atenção ..."
        TxtBarraBusca = BarraAnt
        TxtBarraBusca.SetFocus
        Exit Sub
    End If
    SQL = "SELECT Processo,Empresa  FROM CapProcesso WHERE Barra IN(" + AspTip + TxtBarraBusca + AspTip + "," + AspTip + BarraDig + AspTip + ")"
    Set TblCapProcesso = AbreTabela.SqlSELECT(SQL)
    If TblCapProcesso.EOF Then
        MsgBox "CODIGO DE BARRA NÃO CADASTRADO NO SISTEMA", vbCritical, "Atenção ..."
        TxtBarraBusca = ""
        TxtBarraBusca.SetFocus
        Set TblCapProcesso = Nothing
        Exit Sub
    End If
    If TblCapProcesso("Empresa") <> TblWorkEmp("Empresa") Then
        MsgBox "Não Cadastrado para esta empresa ", vbCritical, "Atenção ..."
        TxtBarraBusca = ""
        TxtBarraBusca.SetFocus
        Set TblCapProcesso = Nothing
        Exit Sub
    End If
    Processo = TblCapProcesso("Processo")
    Set TblCapProcesso = Nothing
    For A = 0 To ListaSelecao.ListCount - 1
        If Left(ListaSelecao.List(A), 9) = Processo Then
           ListaSelecao.ListIndex = A
           ListaSelecao_DblClick
           TxtBarraBusca = ""
           TxtBarraBusca.SetFocus
           Exit Sub
        End If
    Next A
    MsgBox "O PROCESSO " + Processo + " DESTE CODIGO DE BARRA NÃO ESTÁ SELECIONADO", vbExclamation, "Atenção ..."
    TxtBarraBusca = ""
    Set TblCapProcesso = Nothing
    Exit Sub
CalculaDac:
    MOD11 = "4329876543298765432987654329876543298765432"
    DACBR = Mid(TxtBarraBusca, 1, 4) + Mid(TxtBarraBusca, 6)
    Tot = 0
    For A = 1 To 43
        Mul = Val(Mid(DACBR, A, 1)) * Val(Mid(MOD11, A, 1))
        Tot = Tot + Mul
    Next A
    Resto = Tot - Int(Tot / 11) * 11
    Dac = 11 - Resto
    If Dac = 0 Or Dac = 1 Or Dac > 9 Then Dac = 1
    Return
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
