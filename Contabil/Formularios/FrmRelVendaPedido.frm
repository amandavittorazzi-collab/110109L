VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmRelVendaPedido 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação de Pedidos de Vendas"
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
   Icon            =   "FrmRelVendaPedido.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11192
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
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   120
         Top             =   4860
         Visible         =   0   'False
         Width           =   4380
         _ExtentX        =   7726
         _ExtentY        =   503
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
         Picture         =   "FrmRelVendaPedido.frx":030A
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Frame FraData 
         Height          =   996
         Left            =   100
         TabIndex        =   15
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
            TabIndex        =   23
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
            TabIndex        =   21
            Top             =   600
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   19
            Top             =   240
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   17
            Top             =   240
            Width           =   1100
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   192
            Left            =   2592
            TabIndex        =   22
            Top             =   600
            Width           =   108
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Registro :"
            Height          =   216
            Left            =   108
            TabIndex        =   20
            Top             =   600
            Width           =   696
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2595
            TabIndex        =   18
            Top             =   270
            Width           =   105
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Data:"
            Height          =   195
            Left            =   105
            TabIndex        =   16
            Top             =   270
            Width           =   390
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmRelVendaPedido.frx":0326
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmRelVendaPedido.frx":08B0
         Style           =   1  'Graphical
         TabIndex        =   72
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmRelVendaPedido.frx":0BBA
         Style           =   1  'Graphical
         TabIndex        =   73
         Top             =   5880
         Width           =   1800
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2190
         Top             =   5910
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
         Begin VB.CheckBox ChkRegistro 
            Caption         =   "ANALISAR REGISTROS ALEATÓRIOS"
            ForeColor       =   &H000000C0&
            Height          =   225
            Left            =   630
            TabIndex        =   74
            Top             =   3240
            Width           =   3195
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   405
            Left            =   15
            TabIndex        =   3
            Top             =   1920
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
            Begin VB.OptionButton OptEntSai 
               Caption         =   "Entrada"
               Height          =   210
               Index           =   0
               Left            =   50
               TabIndex        =   4
               Top             =   150
               Width           =   1480
            End
            Begin VB.OptionButton OptEntSai 
               Caption         =   "Saída"
               Height          =   210
               Index           =   1
               Left            =   1700
               TabIndex        =   5
               Top             =   150
               Width           =   1395
            End
            Begin VB.OptionButton OptEntSai 
               Caption         =   "Geral"
               Height          =   210
               Index           =   2
               Left            =   3100
               TabIndex        =   6
               Top             =   150
               Value           =   -1  'True
               Width           =   1065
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
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   300
            Width           =   4035
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   405
            Left            =   15
            TabIndex        =   11
            Top             =   2715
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
            Begin VB.OptionButton OptCancelado 
               Caption         =   "Não Cancelados"
               Height          =   210
               Index           =   0
               Left            =   50
               TabIndex        =   12
               Top             =   150
               Value           =   -1  'True
               Width           =   1480
            End
            Begin VB.OptionButton OptCancelado 
               Caption         =   "Cancelados"
               Height          =   210
               Index           =   1
               Left            =   1700
               TabIndex        =   13
               Top             =   150
               Width           =   1200
            End
            Begin VB.OptionButton OptCancelado 
               Caption         =   "Ambos"
               Height          =   210
               Index           =   2
               Left            =   3100
               TabIndex        =   14
               Top             =   150
               Width           =   1065
            End
         End
         Begin Threed.SSFrame SSFrame5 
            Height          =   405
            Left            =   15
            TabIndex        =   7
            Top             =   2325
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
            Begin VB.OptionButton OptNota 
               Caption         =   "Ambos"
               Height          =   210
               Index           =   2
               Left            =   3100
               TabIndex        =   10
               Top             =   150
               Value           =   -1  'True
               Width           =   1065
            End
            Begin VB.OptionButton OptNota 
               Caption         =   "Emitidos"
               Height          =   210
               Index           =   1
               Left            =   1700
               TabIndex        =   9
               Top             =   150
               Width           =   1200
            End
            Begin VB.OptionButton OptNota 
               Caption         =   "Não Emitidos"
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   8
               Top             =   150
               Width           =   1480
            End
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6735
         Left            =   4650
         TabIndex        =   25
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
            Index           =   51
            Left            =   3525
            Picture         =   "FrmRelVendaPedido.frx":0EC4
            Style           =   1  'Graphical
            TabIndex        =   48
            ToolTipText     =   "Classificar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   3855
            Picture         =   "FrmRelVendaPedido.frx":178E
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   4185
            Picture         =   "FrmRelVendaPedido.frx":2058
            Style           =   1  'Graphical
            TabIndex        =   50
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
            Index           =   4
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   42
            Top             =   1635
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   1965
            Picture         =   "FrmRelVendaPedido.frx":2922
            Style           =   1  'Graphical
            TabIndex        =   45
            ToolTipText     =   "Filtrar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   1635
            Picture         =   "FrmRelVendaPedido.frx":31EC
            Style           =   1  'Graphical
            TabIndex        =   44
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   1305
            Picture         =   "FrmRelVendaPedido.frx":3AB6
            Style           =   1  'Graphical
            TabIndex        =   43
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
            TabIndex        =   47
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
            TabIndex        =   52
            Top             =   1635
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   63
            Left            =   6400
            Picture         =   "FrmRelVendaPedido.frx":4380
            Style           =   1  'Graphical
            TabIndex        =   55
            ToolTipText     =   "Filtrar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   62
            Left            =   6075
            Picture         =   "FrmRelVendaPedido.frx":4C4A
            Style           =   1  'Graphical
            TabIndex        =   54
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   61
            Left            =   5750
            Picture         =   "FrmRelVendaPedido.frx":5514
            Style           =   1  'Graphical
            TabIndex        =   53
            ToolTipText     =   "Classificar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5750
            Picture         =   "FrmRelVendaPedido.frx":5DDE
            Style           =   1  'Graphical
            TabIndex        =   38
            ToolTipText     =   "Classificar"
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6075
            Picture         =   "FrmRelVendaPedido.frx":66A8
            Style           =   1  'Graphical
            TabIndex        =   39
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6400
            Picture         =   "FrmRelVendaPedido.frx":6F72
            Style           =   1  'Graphical
            TabIndex        =   40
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
            TabIndex        =   37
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
            TabIndex        =   32
            Top             =   540
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   1305
            Picture         =   "FrmRelVendaPedido.frx":783C
            Style           =   1  'Graphical
            TabIndex        =   28
            ToolTipText     =   "Classificar"
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   1635
            Picture         =   "FrmRelVendaPedido.frx":8106
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   1965
            Picture         =   "FrmRelVendaPedido.frx":89D0
            Style           =   1  'Graphical
            TabIndex        =   30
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
            TabIndex        =   27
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
            Height          =   960
            Index           =   7
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   57
            Top             =   2750
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   73
            Left            =   1965
            Picture         =   "FrmRelVendaPedido.frx":929A
            Style           =   1  'Graphical
            TabIndex        =   60
            ToolTipText     =   "Filtrar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   72
            Left            =   1635
            Picture         =   "FrmRelVendaPedido.frx":9B64
            Style           =   1  'Graphical
            TabIndex        =   59
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   71
            Left            =   1305
            Picture         =   "FrmRelVendaPedido.frx":A42E
            Style           =   1  'Graphical
            TabIndex        =   58
            ToolTipText     =   "Classificar"
            Top             =   2398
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
            Height          =   960
            Index           =   8
            Left            =   2304
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   62
            Top             =   2750
            Width           =   4430
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   81
            Left            =   5750
            Picture         =   "FrmRelVendaPedido.frx":ACF8
            Style           =   1  'Graphical
            TabIndex        =   63
            ToolTipText     =   "Classificar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   82
            Left            =   6075
            Picture         =   "FrmRelVendaPedido.frx":B5C2
            Style           =   1  'Graphical
            TabIndex        =   64
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   83
            Left            =   6400
            Picture         =   "FrmRelVendaPedido.frx":BE8C
            Style           =   1  'Graphical
            TabIndex        =   65
            ToolTipText     =   "Filtrar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1740
            Index           =   9
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   67
            Top             =   4060
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   91
            Left            =   5750
            Picture         =   "FrmRelVendaPedido.frx":C756
            Style           =   1  'Graphical
            TabIndex        =   68
            ToolTipText     =   "Classificar"
            Top             =   3718
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   92
            Left            =   6075
            Picture         =   "FrmRelVendaPedido.frx":D020
            Style           =   1  'Graphical
            TabIndex        =   69
            Top             =   3718
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   93
            Left            =   6400
            Picture         =   "FrmRelVendaPedido.frx":D8EA
            Style           =   1  'Graphical
            TabIndex        =   71
            Top             =   3718
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   4185
            Picture         =   "FrmRelVendaPedido.frx":E1B4
            Style           =   1  'Graphical
            TabIndex        =   35
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   3855
            Picture         =   "FrmRelVendaPedido.frx":EA7E
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   3525
            Picture         =   "FrmRelVendaPedido.frx":F348
            Style           =   1  'Graphical
            TabIndex        =   33
            ToolTipText     =   "Classificar"
            Top             =   178
            Width           =   320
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
            TabIndex        =   41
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
            TabIndex        =   46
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
            TabIndex        =   51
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
            TabIndex        =   36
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
            TabIndex        =   31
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
            Height          =   315
            Index           =   1
            Left            =   90
            TabIndex        =   26
            Top             =   195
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
            TabIndex        =   56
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
            TabIndex        =   61
            Top             =   2410
            Width           =   3390
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(9)"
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
            Index           =   9
            Left            =   60
            TabIndex        =   66
            Top             =   3730
            Width           =   5700
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmRelVendaPedido.frx":FC12
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmRelVendaPedido.frx":104DC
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
            TabIndex        =   70
            Top             =   5840
            Width           =   6700
         End
      End
   End
End
Attribute VB_Name = "FrmRelVendaPedido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim A
'*********************************************************************************************************************************
Dim ListaClass(9) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(9) As Integer
Dim LstMax As Integer
Dim LstNom(9) As String
Dim LstTam(9) As Integer
Dim Titulo As String
Dim VarSerieReg As String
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
    If FlagVendaPedidoFicha = True Then
        EmpresaBasica = "": EmpresaBasica = " WHERE Empresa > '50'"
    Else
        EmpresaBasica = "": If TblWorkEmp("Empresa") <= "50" Then EmpresaBasica = " WHERE Empresa <= '50'"
    End If
    '****************************************************************************************************************************
    If EmpresaBasica = "" Then
       EmpresaBasica = " WHERE "
    Else
       EmpresaBasica = EmpresaBasica + " AND "
    End If
    '****************************************************************************************************************************
    TxtRegMin = MNull(PSqlMinTab("VendaPedido", "Registro", EmpresaBasica + " DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax)))
    TxtRegMax = MNull(PSqlMaxTab("VendaPedido", "Registro", EmpresaBasica + " DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax)))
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
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":         LstTam(LstMax) = 2       '1
    LstMax = LstMax + 1: LstNom(LstMax) = "Associado":       LstTam(LstMax) = 4       '2
    LstMax = LstMax + 1: LstNom(LstMax) = "Cfop":            LstTam(LstMax) = 4       '3
    LstMax = LstMax + 1: LstNom(LstMax) = "TipoMovimento":   LstTam(LstMax) = 3       '4
    LstMax = LstMax + 1: LstNom(LstMax) = "Serie":           LstTam(LstMax) = 3       '5
    LstMax = LstMax + 1: LstNom(LstMax) = "Usuario":         LstTam(LstMax) = 30      '6
    LstMax = LstMax + 1: LstNom(LstMax) = "Transportador":   LstTam(LstMax) = 7       '7
    LstMax = LstMax + 1: LstNom(LstMax) = "Destinatario":    LstTam(LstMax) = 7       '8
    LstMax = LstMax + 1: LstNom(LstMax) = "Produto":         LstTam(LstMax) = 7       '9
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + (LstNom(A)))
    Next A
    '****************************************************************************************************************************
    VarSerieReg = "Serie"
    '****************************************************************************************************************************
    LblLista(4).Caption = " TIPOMOV"
    LblLista(7).Caption = " TRANSP"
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
Private Sub ChkRegistro_Click()
    If ChkRegistro.Value = 0 Then
        LstNom(5) = "Serie": LstTam(5) = 3
        VarSerieReg = "Serie"
    Else
        LstNom(5) = "Registro": LstTam(5) = 8
        VarSerieReg = "Registro"
    End If
    LblLista(5).Caption = UCase(" " + (LstNom(5)))
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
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
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub OptEntSai_Click(Index As Integer)
     LimpaLista (0)
End Sub
'*********************************************************************************************************************************
Private Sub OptNota_Click(Index As Integer)
     LimpaLista (0)
End Sub
'*********************************************************************************************************************************
Private Sub OptCancelado_Click(Index As Integer)
     LimpaLista (0)
End Sub
'*********************************************************************************************************************************

'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Menu\Menu.vbp")) Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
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
        SQL = SQL + " FROM  CadEmpresa E,VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   V.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   V.Empresa = E.Codigo" + Chr(13)
        '****************************************************************************************************************************
        If OptEntSai(0).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("E") + Chr(13)
        End If
        If OptEntSai(1).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
        End If
        If OptNota(0).Value = True Then
            SQL = SQL + " AND  V.Nota IS NULL" + Chr(13)
        End If
        If OptNota(1).Value = True Then
            SQL = SQL + " AND  V.Nota IS NOT NULL" + Chr(13)
        End If
        If OptCancelado(0).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk IS NULL" + Chr(13)
        End If
        If OptCancelado(1).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + " GROUP BY E.Codigo,E.Fantasia" + Chr(13)
        SQL = SQL + " ORDER BY E.Codigo,E.Fantasia"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    If Index = 2 Then
        EmpMin = PLstMin(Lista(Index - 1), 2, "L", True)
        EmpMax = PLstMax(Lista(Index - 1), 2, "L", True)
        '************************************************************************************************************************
        SqlWhere = " WHERE VendaPedido.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SqlWhere = SqlWhere + " AND VendaPedido.Empresa BETWEEN " + MSqlStr(EmpMin) + " AND " + MSqlStr(EmpMax)
        '************************************************************************************************************************
        'TxtRegMin = PSqlMinTab("VendaPedido", "Registro", SqlWhere)
        'TxtRegMax = PSqlMaxTab("VendaPedido", "Registro", SqlWhere)
        '************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadAssociado C,VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   V.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   V.Associado = C.Codigo" + Chr(13)
        If OptEntSai(0).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("E") + Chr(13)
        End If
        If OptEntSai(1).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
        End If
        If OptNota(0).Value = True Then
            SQL = SQL + " AND  V.Nota IS NULL" + Chr(13)
        End If
        If OptNota(1).Value = True Then
            SQL = SQL + " AND  V.Nota IS NOT NULL" + Chr(13)
        End If
        If OptCancelado(0).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk IS NULL" + Chr(13)
        End If
        If OptCancelado(1).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome" + Chr(13)
        SQL = SQL + " ORDER BY C.Codigo,C.Nome" + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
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
        SQL = SQL + " FROM  LivCfop C,VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   V.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   V.Cfop = C.Codigo" + Chr(13)
        If OptEntSai(0).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("E") + Chr(13)
        End If
        If OptEntSai(1).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
        End If
        If OptNota(0).Value = True Then
            SQL = SQL + " AND  V.Nota IS NULL" + Chr(13)
        End If
        If OptNota(1).Value = True Then
            SQL = SQL + " AND  V.Nota IS NOT NULL" + Chr(13)
        End If
        If OptCancelado(0).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk IS NULL" + Chr(13)
        End If
        If OptCancelado(1).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Associado") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome" + Chr(13)
        SQL = SQL + " ORDER BY C.Codigo,C.Nome"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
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
        SQL = SQL + " FROM  CadTipoMovimento C,VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   V.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   V.TipoMovimento = C.Codigo" + Chr(13)
        If OptEntSai(0).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("E") + Chr(13)
        End If
        If OptEntSai(1).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
        End If
        If OptNota(0).Value = True Then
            SQL = SQL + " AND  V.Nota IS NULL" + Chr(13)
        End If
        If OptNota(1).Value = True Then
            SQL = SQL + " AND  V.Nota IS NOT NULL" + Chr(13)
        End If
        If OptCancelado(0).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk IS NULL" + Chr(13)
        End If
        If OptCancelado(1).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Associado") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Cfop") + Chr(13)
        SQL = SQL + " GROUP BY C.Codigo,C.Nome" + Chr(13)
        SQL = SQL + " ORDER BY C.Codigo,C.Nome"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 5 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " NVL(V." + VarSerieReg + ",'NUL') AS " + VarSerieReg + Chr(13)
        SQL = SQL + " FROM  VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   V.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        If OptEntSai(0).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("E") + Chr(13)
        End If
        If OptEntSai(1).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
        End If
        If OptNota(0).Value = True Then
            SQL = SQL + " AND  V.Nota IS NULL" + Chr(13)
        End If
        If OptNota(1).Value = True Then
            SQL = SQL + " AND  V.Nota IS NOT NULL" + Chr(13)
        End If
        If OptCancelado(0).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk IS NULL" + Chr(13)
        End If
        If OptCancelado(1).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Associado") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "V.TipoMovimento") + Chr(13)
        SQL = SQL + " GROUP BY V." + VarSerieReg + Chr(13)
        SQL = SQL + " ORDER BY V." + VarSerieReg
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons(VarSerieReg) + Space(220), 220) + TblCons(VarSerieReg))
                Else
                    Lista(Index).AddItem (Left(TblCons(VarSerieReg) + Space(220), 220) + TblCons(VarSerieReg))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 6 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.UsuarioCadastro AS UsuarioCadastro" + Chr(13)
        SQL = SQL + " FROM  VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   V.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        If OptEntSai(0).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("E") + Chr(13)
        End If
        If OptEntSai(1).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
        End If
        If OptNota(0).Value = True Then
            SQL = SQL + " AND  V.Nota IS NULL" + Chr(13)
        End If
        If OptNota(1).Value = True Then
            SQL = SQL + " AND  V.Nota IS NOT NULL" + Chr(13)
        End If
        If OptCancelado(0).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk IS NULL" + Chr(13)
        End If
        If OptCancelado(1).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Associado") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "V.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(V." + VarSerieReg + ",'NUL')") + Chr(13)
        SQL = SQL + " GROUP BY V.UsuarioCadastro" + Chr(13)
        SQL = SQL + " ORDER BY V.UsuarioCadastro"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 7 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " F.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " F.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  VendaTransportador T,CadFornecedor F,VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   V.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   V.Transportador = T.Chave" + Chr(13)
        SQL = SQL + " AND   T.Codigo = F.Codigo" + Chr(13)
        If OptEntSai(0).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("E") + Chr(13)
        End If
        If OptEntSai(1).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
        End If
        If OptNota(0).Value = True Then
            SQL = SQL + " AND  V.Nota IS NULL" + Chr(13)
        End If
        If OptNota(1).Value = True Then
            SQL = SQL + " AND  V.Nota IS NOT NULL" + Chr(13)
        End If
        If OptCancelado(0).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk IS NULL" + Chr(13)
        End If
        If OptCancelado(1).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Associado") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "V.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(V." + VarSerieReg + ",'NUL')") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "V.UsuarioCadastro") + Chr(13)
        SQL = SQL + " GROUP BY F.Codigo,F.Nome" + Chr(13)
        SQL = SQL + " ORDER BY F.Codigo,F.Nome"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 8 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " D.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " D.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  " + TabelaDestinatario + " D,VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   V.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   V.Destinatario = D.Codigo" + Chr(13)
        If OptEntSai(0).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("E") + Chr(13)
        End If
        If OptEntSai(1).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
        End If
        If OptNota(0).Value = True Then
            SQL = SQL + " AND  V.Nota IS NULL" + Chr(13)
        End If
        If OptNota(1).Value = True Then
            SQL = SQL + " AND  V.Nota IS NOT NULL" + Chr(13)
        End If
        If OptCancelado(0).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk IS NULL" + Chr(13)
        End If
        If OptCancelado(1).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Associado") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "V.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(V." + VarSerieReg + ",'NUL')") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "V.UsuarioCadastro") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(7), LstTam(7), "R", True, "SUBSTR(V.Transportador,1,7)") + Chr(13)
        SQL = SQL + " GROUP BY D.Codigo,D.Nome" + Chr(13)
        SQL = SQL + " ORDER BY D.Codigo,D.Nome"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 9 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " P.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,VendaPedido V,VendaPedidoItem I" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        If OptEntSai(0).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("E") + Chr(13)
        End If
        If OptEntSai(1).Value = True Then
           SQL = SQL + " AND   V.EntSai = " + MSqlStr("S") + Chr(13)
        End If
        If OptNota(0).Value = True Then
            SQL = SQL + " AND  V.Nota IS NULL" + Chr(13)
        End If
        If OptNota(1).Value = True Then
            SQL = SQL + " AND  V.Nota IS NOT NULL" + Chr(13)
        End If
        If OptCancelado(0).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk IS NULL" + Chr(13)
        End If
        If OptCancelado(1).Value = True Then
            SQL = SQL + " AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Associado") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "V.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(V." + VarSerieReg + ",'NUL')") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "V.UsuarioCadastro") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(7), LstTam(7), "R", True, "SUBSTR(V.Transportador,1,7)") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(8), LstTam(8), "R", True, "V.Destinatario") + Chr(13)
        SQL = SQL + " GROUP BY P.Codigo,P.Nome" + Chr(13)
        SQL = SQL + " ORDER BY P.Codigo,P.Nome"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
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
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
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
    Termometro.Value = 1
    '************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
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
        SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
        SQL = SQL + " (Empresa,DataBase,Filtro)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + " " + AspTip + Left(LstNom(A) + ":" + PLstSel("T", Lista(A), LstTam(A), "R", True), 2048) + AspTip + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
    Next A
    Termometro.Value = 3
    '****************************************************************************************************************************
    Me.Caption = "Gerando Tabela Auxiliar - VendaPedidoRel..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".VendaPedidoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = 4
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".VendaPedidoRel AS " + Chr(13)
    SQL = SQL + " SELECT * FROM VendaPedido" + Chr(13)
    SQL = SQL + " WHERE Registro IN(" + Chr(13)
    SQL = SQL + "                   SELECT V.Registro FROM VendaPedido V,VendaPedidoItem I" + Chr(13)
    SQL = SQL + "                   WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    If OptEntSai(0).Value = True Then
       SQL = SQL + "                   AND   V.EntSai = " + MSqlStr("E") + Chr(13)
    End If
    If OptEntSai(1).Value = True Then
       SQL = SQL + "                   AND   V.EntSai = " + MSqlStr("S") + Chr(13)
    End If
    If OptNota(0).Value = True Then
        SQL = SQL + "                   AND  V.Nota IS NULL" + Chr(13)
    End If
    If OptNota(1).Value = True Then
        SQL = SQL + "                   AND  V.Nota IS NOT NULL" + Chr(13)
    End If
    If OptCancelado(0).Value = True Then
        SQL = SQL + "                   AND  V.CanceladoOk IS NULL" + Chr(13)
    End If
    If OptCancelado(1).Value = True Then
        SQL = SQL + "                   AND  V.CanceladoOk = " + MSqlStr("X") + Chr(13)
    End If
    If PLstCount(Lista(9)) <> Lista(9).ListCount Then
        SQL = SQL + "                   AND   V.Registro = I.Registro" + Chr(13)
    End If
    SQL = SQL + "                   " + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Associado") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Cfop") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(4), LstTam(4), "R", True, "V.TipoMovimento") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(V." + VarSerieReg + ",'NULL')") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(6), LstTam(6), "R", True, "V.UsuarioCadastro") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(7), LstTam(7), "R", True, "SUBSTR(V.Transportador,1,7)") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(8), LstTam(8), "R", True, "V.Destinatario") + Chr(13)
    SQL = SQL + "                   " + PLstSel("A", Lista(9), LstTam(9), "R", True, "I.Produto") + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 6
    '******************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + UsuarioOracle + ".VendaPedidoRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = 8
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".VendaPedidoItemRel"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 9
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".VendaPedidoItemRel AS " + Chr(13)
    SQL = SQL + " SELECT * FROM VendaPedidoItem" + Chr(13)
    SQL = SQL + " WHERE Registro IN(" + Chr(13)
    SQL = SQL + "                   SELECT Registro FROM " + UsuarioOracle + ".VendaPedidoRel" + Chr(13)
    SQL = SQL + "                   " + PLstSel("W", Lista(9), LstTam(9), "R", True, "Produto") + Chr(13)
    SQL = SQL + "                  )"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 12
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + UsuarioOracle + ".VendaPedidoRel (Registro,Produto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 14
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Produto ON " + UsuarioOracle + ".VendaPedidoRel (Produto,Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 16
    '****************************************************************************************************************************
    Me.Caption = "Criando Tabela RelObs"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".RelObs"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".RelObs (Empresa VARCHAR2(2) NOT NULL,Observacao  VARCHAR2(4000) NOT NULL)"
    AbreTabela.SqlSELECT (SQL)
    RelObs = ""
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + UsuarioOracle + ".VendaPedidoRel ADD (CodObs   VARCHAR(3))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + UsuarioOracle + ".VendaPedidoRel SET" + Chr(13)
    SQL = SQL + "CodObs =  Substr('000'||SUBSTR(TRIM(REPLACE(TO_CHAR(SUBSTR(Observacao,1,10)),'-','')),1,INSTR(TRIM(REPLACE(TO_CHAR(SUBSTR(Observacao,1,10)),'-','')),' ')-1) ,LENGTH('000'||SUBSTR(TRIM(REPLACE(TO_CHAR(SUBSTR(Observacao,1,10)),'-','')),1,INSTR(TRIM(REPLACE(TO_CHAR(SUBSTR(Observacao,1,10)),'-','')),' ')-1))-2)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
