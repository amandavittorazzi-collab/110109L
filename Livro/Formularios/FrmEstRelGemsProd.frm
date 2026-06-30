VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmEstRelGemsProd 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação do Cadastro de Gems (COM PRODUTO)"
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
   Icon            =   "FrmEstRelGemsProd.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6400
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11289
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
      Begin VB.Frame FraData 
         Height          =   996
         Left            =   100
         TabIndex        =   14
         Top             =   3768
         Width           =   4400
         Begin VB.TextBox TxtRegMax 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3096
            MaxLength       =   8
            TabIndex        =   22
            Top             =   600
            Width           =   1100
         End
         Begin VB.TextBox TxtRegMin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   996
            MaxLength       =   8
            TabIndex        =   20
            Top             =   600
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   18
            Top             =   240
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   16
            Top             =   240
            Width           =   1100
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   192
            Left            =   2592
            TabIndex        =   21
            Top             =   600
            Width           =   108
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Registro :"
            Height          =   216
            Left            =   108
            TabIndex        =   19
            Top             =   600
            Width           =   696
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2595
            TabIndex        =   17
            Top             =   270
            Width           =   105
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Data:"
            Height          =   195
            Left            =   105
            TabIndex        =   15
            Top             =   270
            Width           =   390
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmEstRelGemsProd.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5150
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   90
         Picture         =   "FrmEstRelGemsProd.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   76
         Top             =   5800
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmEstRelGemsProd.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   77
         Top             =   5800
         Width           =   1800
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2220
         Top             =   5800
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
      Begin Threed.SSFrame FraRelatorio 
         Height          =   3600
         Left            =   100
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   6350
         _StockProps     =   14
         Caption         =   "OPÇÕES DE RELATÓRIOS"
         ForeColor       =   128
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
         Font3D          =   1
         Begin VB.CheckBox ChkEstMovimento 
            Caption         =   "Gerar Movimentação Analítica - ESTMOVIMENTO"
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
            Height          =   300
            Left            =   90
            TabIndex        =   5
            Top             =   2400
            Width           =   4245
         End
         Begin VB.CheckBox ChkAnaProd 
            Caption         =   "Não Analisar Produto"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   300
            Left            =   1980
            TabIndex        =   4
            Top             =   2000
            Width           =   2325
         End
         Begin VB.CheckBox ChkMatricial 
            Caption         =   "Formato Texto"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   300
            Left            =   100
            TabIndex        =   3
            Top             =   2000
            Width           =   1755
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   405
            Left            =   45
            TabIndex        =   6
            Top             =   2730
            Width           =   4305
            _Version        =   65536
            _ExtentX        =   7585
            _ExtentY        =   714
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
            Begin VB.OptionButton OptConferido 
               Caption         =   "Conferidos"
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   7
               Top             =   150
               Width           =   1480
            End
            Begin VB.OptionButton OptConferido 
               Caption         =   "Não Conferidos"
               Height          =   210
               Index           =   1
               Left            =   1900
               TabIndex        =   8
               Top             =   150
               Width           =   1500
            End
            Begin VB.OptionButton OptConferido 
               Caption         =   "Geral"
               Height          =   210
               Index           =   2
               Left            =   3500
               TabIndex        =   9
               Top             =   150
               Value           =   -1  'True
               Width           =   700
            End
         End
         Begin VB.ListBox ListaRelatorio 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1545
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
         Begin Threed.SSFrame SSFrame5 
            Height          =   405
            Left            =   45
            TabIndex        =   10
            Top             =   3135
            Width           =   4305
            _Version        =   65536
            _ExtentX        =   7585
            _ExtentY        =   714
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
            Alignment       =   2
            Font3D          =   1
            Begin VB.OptionButton OptEfetivado 
               Caption         =   "Geral"
               Height          =   210
               Index           =   2
               Left            =   3500
               TabIndex        =   13
               Top             =   150
               Value           =   -1  'True
               Width           =   700
            End
            Begin VB.OptionButton OptEfetivado 
               Caption         =   "Não Efetivados"
               Height          =   210
               Index           =   1
               Left            =   1900
               TabIndex        =   12
               Top             =   150
               Width           =   1500
            End
            Begin VB.OptionButton OptEfetivado 
               Caption         =   "Efetivados Estoque"
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   11
               Top             =   150
               Width           =   1700
            End
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6735
         Left            =   4650
         TabIndex        =   24
         Top             =   180
         Width           =   6795
         _Version        =   65536
         _ExtentX        =   11986
         _ExtentY        =   11880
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
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   93
            Left            =   6400
            Picture         =   "FrmEstRelGemsProd.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   69
            ToolTipText     =   "Filtrar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   92
            Left            =   6075
            Picture         =   "FrmEstRelGemsProd.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   68
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   91
            Left            =   5750
            Picture         =   "FrmEstRelGemsProd.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   67
            ToolTipText     =   "Classificar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   9
            Left            =   4530
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   66
            Top             =   2750
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   51
            Left            =   3525
            Picture         =   "FrmEstRelGemsProd.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   47
            ToolTipText     =   "Classificar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   3855
            Picture         =   "FrmEstRelGemsProd.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   48
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   4185
            Picture         =   "FrmEstRelGemsProd.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   1305
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   780
            Index           =   4
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   41
            Top             =   1635
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   1965
            Picture         =   "FrmEstRelGemsProd.frx":4364
            Style           =   1  'Graphical
            TabIndex        =   44
            ToolTipText     =   "Filtrar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   1635
            Picture         =   "FrmEstRelGemsProd.frx":4C2E
            Style           =   1  'Graphical
            TabIndex        =   43
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   1305
            Picture         =   "FrmEstRelGemsProd.frx":54F8
            Style           =   1  'Graphical
            TabIndex        =   42
            ToolTipText     =   "Classificar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   5
            Left            =   2304
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   46
            Top             =   1635
            Width           =   2200
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   6
            Left            =   4530
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   51
            Top             =   1635
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   63
            Left            =   6400
            Picture         =   "FrmEstRelGemsProd.frx":5DC2
            Style           =   1  'Graphical
            TabIndex        =   54
            ToolTipText     =   "Filtrar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   62
            Left            =   6075
            Picture         =   "FrmEstRelGemsProd.frx":668C
            Style           =   1  'Graphical
            TabIndex        =   53
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   61
            Left            =   5750
            Picture         =   "FrmEstRelGemsProd.frx":6F56
            Style           =   1  'Graphical
            TabIndex        =   52
            ToolTipText     =   "Classificar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5750
            Picture         =   "FrmEstRelGemsProd.frx":7820
            Style           =   1  'Graphical
            TabIndex        =   37
            ToolTipText     =   "Classificar"
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6075
            Picture         =   "FrmEstRelGemsProd.frx":80EA
            Style           =   1  'Graphical
            TabIndex        =   38
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6400
            Picture         =   "FrmEstRelGemsProd.frx":89B4
            Style           =   1  'Graphical
            TabIndex        =   39
            ToolTipText     =   "Filtrar"
            Top             =   178
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   3
            Left            =   4530
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   36
            Top             =   540
            Width           =   2200
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   2
            Left            =   2304
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   31
            Top             =   540
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   1305
            Picture         =   "FrmEstRelGemsProd.frx":927E
            Style           =   1  'Graphical
            TabIndex        =   27
            ToolTipText     =   "Classificar"
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   1635
            Picture         =   "FrmEstRelGemsProd.frx":9B48
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   1965
            Picture         =   "FrmEstRelGemsProd.frx":A412
            Style           =   1  'Graphical
            TabIndex        =   29
            ToolTipText     =   "Filtrar"
            Top             =   178
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   1
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   26
            Top             =   540
            Width           =   2200
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   7
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   56
            Top             =   2750
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   73
            Left            =   1965
            Picture         =   "FrmEstRelGemsProd.frx":ACDC
            Style           =   1  'Graphical
            TabIndex        =   59
            ToolTipText     =   "Filtrar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   72
            Left            =   1635
            Picture         =   "FrmEstRelGemsProd.frx":B5A6
            Style           =   1  'Graphical
            TabIndex        =   58
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   71
            Left            =   1305
            Picture         =   "FrmEstRelGemsProd.frx":BE70
            Style           =   1  'Graphical
            TabIndex        =   57
            ToolTipText     =   "Classificar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   8
            Left            =   2304
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   61
            Top             =   2750
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   81
            Left            =   3525
            Picture         =   "FrmEstRelGemsProd.frx":C73A
            Style           =   1  'Graphical
            TabIndex        =   62
            ToolTipText     =   "Classificar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   82
            Left            =   3855
            Picture         =   "FrmEstRelGemsProd.frx":D004
            Style           =   1  'Graphical
            TabIndex        =   63
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   83
            Left            =   4185
            Picture         =   "FrmEstRelGemsProd.frx":D8CE
            Style           =   1  'Graphical
            TabIndex        =   64
            ToolTipText     =   "Filtrar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1740
            Index           =   10
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   71
            Top             =   4060
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   101
            Left            =   5750
            Picture         =   "FrmEstRelGemsProd.frx":E198
            Style           =   1  'Graphical
            TabIndex        =   72
            ToolTipText     =   "Classificar"
            Top             =   3718
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   102
            Left            =   6075
            Picture         =   "FrmEstRelGemsProd.frx":EA62
            Style           =   1  'Graphical
            TabIndex        =   73
            Top             =   3718
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   103
            Left            =   6400
            Picture         =   "FrmEstRelGemsProd.frx":F32C
            Style           =   1  'Graphical
            TabIndex        =   75
            Top             =   3718
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   4185
            Picture         =   "FrmEstRelGemsProd.frx":FBF6
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   3855
            Picture         =   "FrmEstRelGemsProd.frx":104C0
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   3525
            Picture         =   "FrmEstRelGemsProd.frx":10D8A
            Style           =   1  'Graphical
            TabIndex        =   32
            ToolTipText     =   "Classificar"
            Top             =   178
            Width           =   320
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(9)"
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   9
            Left            =   4530
            TabIndex        =   65
            Top             =   2410
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(4)"
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   4
            Left            =   60
            TabIndex        =   40
            Top             =   1305
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(5)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   5
            Left            =   2310
            TabIndex        =   45
            Top             =   1305
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(6)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   6
            Left            =   4530
            TabIndex        =   50
            Top             =   1305
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(3)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   312
            Index           =   3
            Left            =   4536
            TabIndex        =   35
            Top             =   190
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(2)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   312
            Index           =   2
            Left            =   2304
            TabIndex        =   30
            Top             =   190
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(1)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   312
            Index           =   1
            Left            =   60
            TabIndex        =   25
            Top             =   190
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(7)"
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   7
            Left            =   60
            TabIndex        =   55
            Top             =   2410
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(8)"
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   8
            Left            =   2304
            TabIndex        =   60
            Top             =   2410
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(10)"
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
            Height          =   315
            Index           =   10
            Left            =   60
            TabIndex        =   70
            Top             =   3730
            Width           =   5700
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmEstRelGemsProd.frx":11654
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmEstRelGemsProd.frx":11F1E
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00E3FDFB&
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
            Height          =   255
            Left            =   60
            TabIndex        =   74
            Top             =   5840
            Width           =   6700
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   100
         Top             =   4800
         Visible         =   0   'False
         Width           =   4400
         _ExtentX        =   7752
         _ExtentY        =   450
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmEstRelGemsProd.frx":127E8
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin Crystal.CrystalReport ImprimirTxt 
         Left            =   1830
         Top             =   5800
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         Destination     =   2
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         PrintFileType   =   2
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
   End
End
Attribute VB_Name = "FrmEstRelGemsProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'*********************************************************************************************************************************
Dim ListaClass(10) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(10) As Integer
Dim LstMax As Integer
Dim LstNom(10) As String
Dim LstTam(10) As Integer
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    TxtDataMin = MDataPri(Format(TblWorkEmp("Data"), "DD/MM/YYYY"))
    TxtDataMax = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    If EmpresaFixa = "00" And Flag51 = False Then
        TxtRegMin = PSqlMinTab("EstGems", "Registro", "WHERE Empresa <= '50'")
        TxtRegMax = PSqlMaxTab("EstGems", "Registro", "WHERE Empresa <= '50'")
    End If
    If EmpresaFixa = "00" And Flag51 = True Then
        TxtRegMin = PSqlMinTab("EstGems", "Registro")
        TxtRegMax = PSqlMaxTab("EstGems", "Registro")
    End If
    If EmpresaFixa <> "00" And Flag51 = False Then
        TxtRegMin = PSqlMinTab("EstGems", "Registro", "WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")))
        TxtRegMax = PSqlMaxTab("EstGems", "Registro", "WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")))
    End If
    If EmpresaFixa <> "00" And Flag51 = True Then
        TxtRegMin = PSqlMinTab("EstGems", "Registro", "WHERE Empresa =  " + MSqlStr(MFormat(TblWorkEmp("Empresa") + 50, "##")))
        TxtRegMax = PSqlMaxTab("EstGems", "Registro", "WHERE Empresa =  " + MSqlStr(MFormat(TblWorkEmp("Empresa") + 50, "##")))
    End If
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":         LstTam(LstMax) = 2       ' 1
    LstMax = LstMax + 1: LstNom(LstMax) = "TipoGems":        LstTam(LstMax) = 1       ' 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Cfop":            LstTam(LstMax) = 4       ' 3
    LstMax = LstMax + 1: LstNom(LstMax) = "TipoMovimento":   LstTam(LstMax) = 3       ' 4
    LstMax = LstMax + 1: LstNom(LstMax) = "Usuario":         LstTam(LstMax) = 30      ' 5
    LstMax = LstMax + 1: LstNom(LstMax) = "Emitente":        LstTam(LstMax) = 7       ' 6
    LstMax = LstMax + 1: LstNom(LstMax) = "Setor":           LstTam(LstMax) = 2       ' 7
    LstMax = LstMax + 1: LstNom(LstMax) = "Classe":          LstTam(LstMax) = 5       ' 8
    LstMax = LstMax + 1: LstNom(LstMax) = "Grupo":           LstTam(LstMax) = 5       ' 9
    LstMax = LstMax + 1: LstNom(LstMax) = "Produto":         LstTam(LstMax) = 7       '10
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + (LstNom(A)))
    Next A
    '****************************************************************************************************************************
    LblLista(4).Caption = "TIP.MOV."
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    LblData.Visible = False
    TxtData.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub

Private Sub ChkAnaProd_Click()
    If ChkAnaProd.Value = 1 Then
       Me.Hide
       FrmEstRelGems.ChkAnaProd.Value = 0
       FrmEstRelGems.Show
       ChkAnaProd.Value = 0
    End If
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Close #1
    End If
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub

'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    TxtDataMin.BackColor = &H80000005
    If Len(TxtDataMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
        LimpaLista (0)
    End If
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    TxtDataMax.BackColor = &H80000005
    If Len(TxtDataMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtRegMin_GotFocus()
    TxtRegMin.SelStart = 0
    TxtRegMin.SelLength = Len(TxtRegMin)
    TxtRegMin.BackColor = &H80000016
End Sub
Private Sub TxtRegMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegMin_LostFocus()
    TxtRegMin.BackColor = &H80000005
    If TxtRegMin <> "" Then
        MascTip = "########": MascCpo = TxtRegMin: Mascara: TxtRegMin = MascRet
        If Left(TxtRegMin, 2) = "00" Then TxtRegMin = TblWorkEmp("Empresa") + Mid(TxtRegMin, 3)
        LimpaLista (0)
    End If
End Sub
Private Sub TxtRegMax_GotFocus()
    TxtRegMax.SelStart = 0
    TxtRegMax.SelLength = Len(TxtRegMax)
    TxtRegMax.BackColor = &H80000016
End Sub
Private Sub TxtRegMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegMax_LostFocus()
    TxtRegMax.BackColor = &H80000005
    If TxtRegMax <> "" Then
        MascTip = "########": MascCpo = TxtRegMax: Mascara: TxtRegMax = MascRet
        If Left(TxtRegMax, 2) = "00" Then TxtRegMax = TblWorkEmp("Empresa") + Mid(TxtRegMax, 3)
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub OptConferido_Click(Index As Integer)
     LimpaLista (0)
    '****************************************************************************************************************************
    TxtRegMin = PSqlMinTab("EstGems", "Registro")
    TxtRegMax = PSqlMaxTab("EstGems", "Registro")
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub OptEfetivado_Click(Index As Integer)
     LimpaLista (0)
    '****************************************************************************************************************************
    TxtRegMin = PSqlMinTab("EstGems", "Registro")
    TxtRegMax = PSqlMaxTab("EstGems", "Registro")
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Menu\Menu.Vbp")) Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
            ListaRelatorio.SetFocus
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    For A = LstMax To 1 Step -1
        If Index = A Then Exit For
        Lista(A).Clear
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).Enabled = False
        CmdLista(A * 10 + 2).Enabled = False
        CmdLista(A * 10 + 3).Enabled = False
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).ToolTipText = "Classificar"
        CmdLista(A * 10 + 2).ToolTipText = "Todos"
        CmdLista(A * 10 + 3).ToolTipText = "Filtrar"
        '************************************************************************************************************************
        LblLista(A).BackColor = &H8000000F
    Next A
End Function
Private Sub Lista_DblClick(Index As Integer)
    LstIndex = Lista(Index).ListIndex
    If LstIndex < 0 Then Exit Sub
    LstTop = Lista(Index).TopIndex
    If Lista(Index).Selected(LstIndex) = True Then
        Lista(Index).Selected(LstIndex) = False
    Else
        Lista(Index).Selected(LstIndex) = True
    End If
    Lista(Index).TopIndex = LstTop
End Sub
Private Sub Lista_Click(Index As Integer)
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
End Sub
Private Sub Lista_ItemCheck(Index As Integer, Item As Integer)
    If CmdLista(Index * 10 + 2).ToolTipText = "" Then Exit Sub
    Dim Ok As Boolean
    Ok = False
    ListaClick = True
    For A = 0 To Lista(Index).ListCount - 1
        If Lista(Index).Selected(A) = True Then
            Ok = True
            Exit For
        End If
    Next A
    If Ok = True Then
        CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
    Else
        CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
    End If
    If CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture Then
        CmdLista(Index * 10 + 2).ToolTipText = "Todos"
        CmdLista(Index * 10 + 3).Enabled = False
    Else
        CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
        CmdLista(Index * 10 + 3).Enabled = True
    End If
    LimpaLista (Index)
End Sub
Private Sub CmdLista_Click(Indice As Integer)
    CmdIndex = Indice Mod 10
    Index = Indice \ 10
    LimpaLista (Index)
    If CmdIndex = 1 Then
        If ListaClass(Index) = False Then
            ListaClass(Index) = True
        Else
            ListaClass(Index) = False
        End If
        CarregaLista (Index)
        Exit Sub
    End If
    If CmdIndex = 2 Then
        Lista(Index).Visible = False
        DoEvents
        If InStr(UCase(CmdLista(Index * 10 + 2).ToolTipText), UCase("Todos")) <> 0 Then
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = True
            Next A
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
            CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
            CmdLista(Index * 10 + 3).Enabled = True
        Else
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = False
            Next A
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
            CmdLista(Index * 10 + 2).ToolTipText = "Todos"
            CmdLista(Index * 10 + 3).Enabled = False
        End If
        Lista(Index).Visible = True
        DoEvents
        Exit Sub
    End If
    If CmdIndex = 3 Then
        Dim Itens As Integer
        Itens = 0
        For A = 0 To Lista(Index).ListCount - 1
            If Lista(Index).Selected(A) = True Then
                Itens = Itens + 1
            End If
        Next A
        ListaItem(Index) = Itens
        '************************************************************************************************************************
        '************************************************************************************************************************
        CarregaLista (Index + 1)
    End If
End Sub
Function CarregaLista(ByVal Index As Integer)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = LstMax + 1 Then
        CmdImpOK.Enabled = True
        Exit Function
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 1 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " E.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " E.Fantasia AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadEmpresa E,EstGems M" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Empresa = E.Codigo" + Chr(13)
        If EmpresaFixa = "00" And Flag51 = False Then
            SQL = SQL + " AND    Empresa <= '50'" + Chr(13)
        End If
        If EmpresaFixa <> "00" And Flag51 = False Then
            SQL = SQL + " AND    Empresa =  " + MSqlStr(TblWorkEmp("Empresa"))
        End If
        If EmpresaFixa <> "00" And Flag51 = True Then
            SQL = SQL + " AND    Empresa =  " + MSqlStr(MFormat(TblWorkEmp("Empresa") + 50, "##"))
        End If
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + " GROUP BY E.Codigo,E.Fantasia"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
        If EmpresaFixa <> "00" Then
           Lista(1).Selected(0) = True
        End If
        
    End If
    If Index = 2 Then
        EmpMin = PLstMin(Lista(Index - 1), 2, "L", True)
        EmpMax = PLstMax(Lista(Index - 1), 2, "L", True)
        '************************************************************************************************************************
        SqlWhere = " WHERE EstGems.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SqlWhere = SqlWhere + " AND EstGems.Empresa BETWEEN " + MSqlStr(EmpMin) + " AND " + MSqlStr(EmpMax)
        '************************************************************************************************************************
        If EmpMin <> Left(TxtRegMin, 2) Then TxtRegMin = PSqlMinTab("EstGems", "Registro", SqlWhere)
        If EmpMax <> Left(TxtRegMax, 2) Then TxtRegMax = PSqlMaxTab("EstGems", "Registro", SqlWhere)
        '************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  EstTipoGems C,EstGems M" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.TipoGems = C.Codigo" + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Descricao"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 3 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  LivCfop C,EstGems M" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Cfop = C.Codigo" + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 4 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadTipoMovimento C,EstGems M" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.TipoMovimento = C.Codigo" + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Cfop") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 5 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " NVL(M.UsuarioCadastro,'NÃO DEFINIDO') AS UsuarioCadastro" + Chr(13)
        SQL = SQL + " FROM  EstGems M" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.TipoMovimento") + Chr(13)
        SQL = SQL + " GROUP BY NVL(M.UsuarioCadastro,'NÃO DEFINIDO')"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("UsuarioCadastro") + Space(220), 220) + TblCons("UsuarioCadastro"))
                Else
                    Lista(Index).AddItem (Left(TblCons("UsuarioCadastro") + Space(220), 220) + TblCons("UsuarioCadastro"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 6 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadFornecedor C,EstGems M" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.DocumentoEmitente = C.Codigo" + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(M.UsuarioCadastro,'NÃO DEFINIDO')") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
               If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 7 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProdutoSetor C,CadProduto P,EstGems M,EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Setor = C.Codigo" + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(M.UsuarioCadastro,'NÃO DEFINIDO')") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "M.DocumentoEmitente") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Lista(Index).AddItem (Left("00-SEM SETORES DE PRODUTOS" + Space(220), 220) + "00")
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 8 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProdutoClasse C,CadProduto P,EstGems M,EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Classe = C.Codigo" + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(M.UsuarioCadastro,'NÃO DEFINIDO')") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "M.DocumentoEmitente") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(7), LstTam(7), "R", True, "P.Setor") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Lista(Index).AddItem (Left("00000-SEM CLASSES DE PRODUTOS" + Space(220), 220) + "00000")
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 9 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProdutoGrupo C,CadProduto P,EstGems M,EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Grupo = C.Codigo" + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(M.UsuarioCadastro,'NÃO DEFINIDO')") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "M.DocumentoEmitente") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(7), LstTam(7), "R", True, "P.Setor") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(8), LstTam(8), "R", True, "P.Classe") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Lista(Index).AddItem (Left("00000-SEM GRUPOS DE PRODUTOS" + Space(220), 220) + "00000")
        End If
        Set TblCons = Nothing
    End If

    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 10 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProduto C,EstGems M,EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = C.Codigo" + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(M.UsuarioCadastro,'NÃO DEFINIDO')") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "M.DocumentoEmitente") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(7), LstTam(7), "R", True, "C.Setor") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(8), LstTam(8), "R", True, "C.Classe") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(9), LstTam(9), "R", True, "C.Grupo") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL) '
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Lista(Index).AddItem (Left("00000-0-SEM PRODUTOS" + Space(220), 220) + "XXXXX-X")
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '****************************************************************************************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Function
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
         ListaRelatorio.SetFocus
         Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
   '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 16
    Termometro.Visible = True
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To 99
        '************************************************************************************************************************
        SQL = "INSERT INTO " + UsuarioOracle + ".WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO)"
        SQL = SQL + " VALUES ("
        SQL = SQL + AspTip + Right("00" + CStr(A), 2) + AspTip + ","
        SQL = SQL + AspTip + " PERÍODO : " + TxtDataMin + " A " + TxtDataMax + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".WorkEmpObsDesc"
    AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".EstGemsRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".EstGemsItemRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".EstMovimentoRel"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    Termometro.Value = 1
    '************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObsDesc" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " DataBase      DATE        ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 2
    '************************************************************************************************************************
    For A = 1 To LstMax
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObsDesc" + Chr(13)
        SQL = SQL + " (Empresa,DataBase,Filtro)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Left(LstNom(A) + ":" + PLstSel("T", Lista(A), LstTam(A), "R", True), 2048)) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
    Next A
    Termometro.Value = 3
    '****************************************************************************************************************************
    Me.Caption = "Gerando Tabela Auxiliar - EstGemsRel..."
    '****************************************************************************************************************************
    Termometro.Value = 4
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".EstGemsRel AS " + Chr(13)
    SQL = SQL + " SELECT * FROM EstGems" + Chr(13)
    SQL = SQL + " WHERE Registro IN(" + Chr(13)
    SQL = SQL + "                   SELECT M.Registro FROM EstGems M,EstGemsItem I" + Chr(13)
    SQL = SQL + "                   WHERE M.Registro =  I.Registro" + Chr(13)
    SQL = SQL + "                   AND   M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    SQL = SQL + "                   AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        If OptConferido(0).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NOT NULL" + Chr(13)
        End If
        If OptConferido(1).Value = True Then
           SQL = SQL + "                   AND   M.ConferidoOk IS NULL" + Chr(13)
        End If
        If OptEfetivado(0).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS NOT NULL" + Chr(13)
        End If
        If OptEfetivado(1).Value = True Then
            SQL = SQL + "                   AND  M.EstoqueOk IS  NULL" + Chr(13)
        End If
    SQL = SQL + "                   " + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Cfop") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.TipoMovimento") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(M.UsuarioCadastro,'NÃO DEFINIDO')") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(6), LstTam(6), "R", True, "M.DocumentoEmitente") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(10), LstTam(10), "R", True, "I.Produto") + Chr(13)
    SQL = SQL + "                   GROUP BY M.Registro" + Chr(13)
    SQL = SQL + "                 )"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 6
    '****************************************************************************************************************************
    SQL = " CREATE INDEX " + UsuarioOracle + ".Registro ON " + UsuarioOracle + ".EstGemsRel (Registro,Produto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 8
    '****************************************************************************************************************************
    SQL = " CREATE INDEX " + UsuarioOracle + ".Produto ON " + UsuarioOracle + ".EstGemsRel (Produto,Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 10
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".EstGemsItemRel AS " + Chr(13)
    SQL = SQL + " SELECT * FROM EstGemsItem" + Chr(13)
    SQL = SQL + " WHERE Registro IN(SELECT Registro FROM " + UsuarioOracle + ".EstGemsRel)" + Chr(13)
    SQL = SQL + PLstSel("A", Lista(10), LstTam(10), "R", True, "Produto")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = 12
    '****************************************************************************************************************************
    If ChkEstMovimento.Value = 1 Then
        '****************************************************************************************************************************
        SQL = " CREATE TABLE " + UsuarioOracle + ".EstMovimentoRel AS " + Chr(13)
        SQL = SQL + " SELECT * FROM EstMovimento" + Chr(13)
        SQL = SQL + " WHERE Gems IN(SELECT Registro FROM " + UsuarioOracle + ".EstGemsRel)" + Chr(13)
        SQL = SQL + " AND Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "Empresa")
        SQL = SQL + PLstSel("A", Lista(10), LstTam(10), "R", True, "Produto")
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
    End If
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    If ChkMatricial.Value = 0 Then
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
        Imprimir.WindowTitle = Titulo
        Screen.MousePointer = 0
        Me.Caption = Titulo
        Imprimir.Action = 1
    Else
        ImprimirTxt.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        ImprimirTxt.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
        ImprimirTxt.PrintFileName = "C:\Linner\Video"
        ImprimirTxt.Destination = crptToFile
        Screen.MousePointer = 0
        Me.Caption = Titulo
        ImprimirTxt.Action = 0
        FrmReadMe.Show
    End If
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    On Error Resume Next
    Unload FrmEstRelGemsProd
End Sub
