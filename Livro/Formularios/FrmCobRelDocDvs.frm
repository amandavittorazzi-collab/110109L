VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmCobRelDocDvs 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação de Documentos de Cobrança"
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
   Icon            =   "FrmCobRelDocDvs.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6405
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
      Begin Threed.SSFrame FraRelatorio 
         Height          =   2295
         Left            =   60
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   0
         Width           =   4455
         _Version        =   65536
         _ExtentX        =   7858
         _ExtentY        =   4048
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
            Height          =   1875
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   300
            Width           =   4200
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   435
         Left            =   60
         TabIndex        =   3
         Top             =   2265
         Width           =   4470
         _Version        =   65536
         _ExtentX        =   7885
         _ExtentY        =   767
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin Threed.SSOption OptAberto 
            Height          =   225
            Left            =   100
            TabIndex        =   4
            Top             =   160
            Width           =   795
            _Version        =   65536
            _ExtentX        =   1402
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Aberto"
            ForeColor       =   192
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
         Begin Threed.SSOption OptBaixado 
            Height          =   225
            Left            =   1710
            TabIndex        =   5
            Top             =   160
            Width           =   885
            _Version        =   65536
            _ExtentX        =   1561
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Baixado"
            ForeColor       =   32768
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
         Begin Threed.SSOption OptGeral 
            Height          =   225
            Left            =   3360
            TabIndex        =   6
            Top             =   160
            Width           =   705
            _Version        =   65536
            _ExtentX        =   1235
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Geral"
            ForeColor       =   8388608
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   400
         Left            =   60
         Picture         =   "FrmCobRelDocDvs.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5460
         Width           =   4450
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   400
         Left            =   60
         Picture         =   "FrmCobRelDocDvs.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   67
         Top             =   5900
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   400
         Left            =   2700
         Picture         =   "FrmCobRelDocDvs.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   68
         Top             =   5900
         Width           =   1800
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2070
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
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4600
         TabIndex        =   31
         Top             =   180
         Width           =   6800
         _Version        =   65536
         _ExtentX        =   11994
         _ExtentY        =   10821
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
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   690
            Index           =   6
            Left            =   3430
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   69
            Top             =   2700
            Width           =   3300
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   61
            Left            =   5745
            Picture         =   "FrmCobRelDocDvs.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   58
            ToolTipText     =   "Classificar"
            Top             =   2355
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   62
            Left            =   6075
            Picture         =   "FrmCobRelDocDvs.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   59
            Top             =   2355
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   63
            Left            =   6405
            Picture         =   "FrmCobRelDocDvs.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   60
            ToolTipText     =   "Filtrar"
            Top             =   2355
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
            Left            =   90
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   53
            Top             =   2700
            Width           =   3330
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   5745
            Picture         =   "FrmCobRelDocDvs.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   49
            ToolTipText     =   "Classificar"
            Top             =   1260
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   6075
            Picture         =   "FrmCobRelDocDvs.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   1260
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   6405
            Picture         =   "FrmCobRelDocDvs.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   51
            ToolTipText     =   "Filtrar"
            Top             =   1260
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
            Left            =   3430
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   48
            Top             =   1610
            Width           =   3300
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   3075
            Picture         =   "FrmCobRelDocDvs.frx":4364
            Style           =   1  'Graphical
            TabIndex        =   56
            Top             =   2355
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   2745
            Picture         =   "FrmCobRelDocDvs.frx":4C2E
            Style           =   1  'Graphical
            TabIndex        =   55
            Top             =   2355
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   51
            Left            =   2415
            Picture         =   "FrmCobRelDocDvs.frx":54F8
            Style           =   1  'Graphical
            TabIndex        =   54
            ToolTipText     =   "Classificar"
            Top             =   2355
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5745
            Picture         =   "FrmCobRelDocDvs.frx":5DC2
            Style           =   1  'Graphical
            TabIndex        =   39
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmCobRelDocDvs.frx":668C
            Style           =   1  'Graphical
            TabIndex        =   40
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6405
            Picture         =   "FrmCobRelDocDvs.frx":6F56
            Style           =   1  'Graphical
            TabIndex        =   41
            Top             =   150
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
            Left            =   90
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   33
            Top             =   510
            Width           =   2230
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   1995
            Picture         =   "FrmCobRelDocDvs.frx":7820
            Style           =   1  'Graphical
            TabIndex        =   36
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   1665
            Picture         =   "FrmCobRelDocDvs.frx":80EA
            Style           =   1  'Graphical
            TabIndex        =   35
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   1335
            Picture         =   "FrmCobRelDocDvs.frx":89B4
            Style           =   1  'Graphical
            TabIndex        =   34
            ToolTipText     =   "Classificar"
            Top             =   150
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
            Index           =   2
            Left            =   2340
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   38
            Top             =   510
            Width           =   4400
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
            Left            =   90
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   43
            Top             =   1610
            Width           =   3330
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   3075
            Picture         =   "FrmCobRelDocDvs.frx":927E
            Style           =   1  'Graphical
            TabIndex        =   46
            ToolTipText     =   "Filtrar"
            Top             =   1260
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   2745
            Picture         =   "FrmCobRelDocDvs.frx":9B48
            Style           =   1  'Graphical
            TabIndex        =   45
            Top             =   1260
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   2415
            Picture         =   "FrmCobRelDocDvs.frx":A412
            Style           =   1  'Graphical
            TabIndex        =   44
            ToolTipText     =   "Classificar"
            Top             =   1260
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   71
            Left            =   5745
            Picture         =   "FrmCobRelDocDvs.frx":ACDC
            Style           =   1  'Graphical
            TabIndex        =   63
            ToolTipText     =   "Classificar"
            Top             =   3435
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   72
            Left            =   6075
            Picture         =   "FrmCobRelDocDvs.frx":B5A6
            Style           =   1  'Graphical
            TabIndex        =   64
            Top             =   3435
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   73
            Left            =   6405
            Picture         =   "FrmCobRelDocDvs.frx":BE70
            Style           =   1  'Graphical
            TabIndex        =   65
            ToolTipText     =   "Filtrar"
            Top             =   3435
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
            Height          =   1860
            Index           =   7
            Left            =   90
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   62
            Top             =   3750
            Width           =   6650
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
            Left            =   3430
            TabIndex        =   57
            Top             =   2400
            Width           =   2300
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
            Left            =   90
            TabIndex        =   52
            Top             =   2370
            Width           =   2300
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(4)"
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   4
            Left            =   3430
            TabIndex        =   47
            Top             =   1290
            Width           =   2300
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
            TabIndex        =   32
            Top             =   165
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
            Height          =   315
            Index           =   2
            Left            =   2340
            TabIndex        =   37
            Top             =   165
            Width           =   3390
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
            Height          =   315
            Index           =   3
            Left            =   90
            TabIndex        =   42
            Top             =   1275
            Width           =   2300
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(7)"
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   7
            Left            =   90
            TabIndex        =   61
            Top             =   3450
            Width           =   5650
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmCobRelDocDvs.frx":C73A
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmCobRelDocDvs.frx":D004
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
            Left            =   50
            TabIndex        =   66
            Top             =   5800
            Width           =   6700
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   225
         Left            =   60
         Top             =   5220
         Visible         =   0   'False
         Width           =   4450
         _ExtentX        =   7858
         _ExtentY        =   397
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmCobRelDocDvs.frx":D8CE
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSFrame FraData 
         Height          =   2500
         Left            =   60
         TabIndex        =   7
         Top             =   2655
         Width           =   4455
         _Version        =   65536
         _ExtentX        =   7858
         _ExtentY        =   4410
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
         Begin VB.TextBox TxtEntMax 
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
            Height          =   285
            Left            =   2895
            MaxLength       =   10
            TabIndex        =   15
            Top             =   450
            Width           =   1400
         End
         Begin VB.TextBox TxtEntMin 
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
            Height          =   285
            Left            =   1185
            MaxLength       =   10
            TabIndex        =   13
            Top             =   450
            Width           =   1400
         End
         Begin VB.TextBox TxtRegMin 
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
            Height          =   285
            Left            =   1185
            MaxLength       =   10
            TabIndex        =   9
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtRegMax 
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
            Height          =   285
            Left            =   2895
            MaxLength       =   10
            TabIndex        =   11
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtVenMax 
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
            Height          =   285
            Left            =   2895
            MaxLength       =   10
            TabIndex        =   23
            Top             =   1020
            Width           =   1400
         End
         Begin VB.TextBox TxtVenMin 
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
            Height          =   285
            Left            =   1185
            MaxLength       =   10
            TabIndex        =   21
            Top             =   1020
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiMin 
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
            Height          =   285
            Left            =   1185
            MaxLength       =   10
            TabIndex        =   17
            Top             =   735
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiMax 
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
            Height          =   285
            Left            =   2895
            MaxLength       =   10
            TabIndex        =   19
            Top             =   735
            Width           =   1400
         End
         Begin VB.TextBox TxtPgtMin 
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
            Height          =   285
            Left            =   1185
            MaxLength       =   10
            TabIndex        =   25
            Top             =   1590
            Width           =   1400
         End
         Begin VB.TextBox TxtPgtMax 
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
            Height          =   285
            Left            =   2895
            MaxLength       =   10
            TabIndex        =   27
            Top             =   1590
            Width           =   1400
         End
         Begin VB.TextBox TxtApos 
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
            Height          =   285
            Left            =   2895
            MaxLength       =   10
            TabIndex        =   29
            Top             =   2145
            Width           =   1400
         End
         Begin VB.Label LblDesA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   178
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   2685
            TabIndex        =   14
            Top             =   450
            Width           =   120
         End
         Begin VB.Label LblDes 
            AutoSize        =   -1  'True
            Caption         =   "Entrada :"
            Height          =   210
            Left            =   120
            TabIndex        =   12
            Top             =   450
            Width           =   645
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Registro :"
            Height          =   210
            Left            =   120
            TabIndex        =   8
            Top             =   150
            Width           =   690
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2685
            TabIndex        =   10
            Top             =   150
            Width           =   120
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2685
            TabIndex        =   22
            Top             =   1020
            Width           =   120
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Vencimento :"
            Height          =   210
            Left            =   120
            TabIndex        =   20
            Top             =   1020
            Width           =   945
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Emissão :"
            Height          =   210
            Left            =   120
            TabIndex        =   16
            Top             =   735
            Width           =   690
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2685
            TabIndex        =   18
            Top             =   735
            Width           =   120
         End
         Begin VB.Label LblPgto 
            AutoSize        =   -1  'True
            Caption         =   "Pagamento :"
            Height          =   210
            Left            =   120
            TabIndex        =   24
            Top             =   1590
            Width           =   885
         End
         Begin VB.Label LblPgtoA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   178
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   2685
            TabIndex        =   26
            Top             =   1590
            Width           =   120
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Desconsiderar pagamentos após  :"
            Height          =   210
            Left            =   120
            TabIndex        =   28
            Top             =   2145
            Width           =   2535
         End
      End
   End
End
Attribute VB_Name = "FrmCobRelDocDvs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'*********************************************************************************************************************************
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
'*********************************************************************************************************************************
Dim ListaClass(9) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(9) As Integer
Dim LstMax As Integer
Dim LstNom(9) As String
Dim LstTam(9) As Integer
Dim Titulo As String
'****************************************************************************************************************************
Dim MesAnoBase
'****************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    CarregaDatas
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
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":        LstTam(LstMax) = 2: LblLista(LstMax).Caption = UCase(" " + LstNom(LstMax))
    LstMax = LstMax + 1: LstNom(LstMax) = "Especie":        LstTam(LstMax) = 2: LblLista(LstMax).Caption = UCase(" " + LstNom(LstMax))
    LstMax = LstMax + 1: LstNom(LstMax) = "Cobrador":       LstTam(LstMax) = 3: LblLista(LstMax).Caption = UCase(" Local Cobrança")
    LstMax = LstMax + 1: LstNom(LstMax) = "Banco":          LstTam(LstMax) = 3: LblLista(LstMax).Caption = UCase(" " + LstNom(LstMax))
    LstMax = LstMax + 1: LstNom(LstMax) = "Alinea":         LstTam(LstMax) = 2: LblLista(LstMax).Caption = UCase(" " + LstNom(LstMax))
    LstMax = LstMax + 1: LstNom(LstMax) = "Tipo":           LstTam(LstMax) = 2: LblLista(LstMax).Caption = UCase(" Tp.Cliente")
    LstMax = LstMax + 1: LstNom(LstMax) = "Cliente":        LstTam(LstMax) = 7: LblLista(LstMax).Caption = UCase(" Cliente")
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    CarregaDatas
    '****************************************************************************************************************************
    OptGeral.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaDatas()
    '*******************************************
    Screen.MousePointer = vbHourglass
    '*******************************************
    On Error Resume Next
    '*******************************************
    SQL = "SELECT Min(Registro) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegMin = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Max(Registro) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegMax = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    '*******************************************
    SQL = "SELECT Min(Entrada) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Entrada <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEntMin = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Max(Entrada) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Entrada <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEntMax = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Min(Emissao) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEmiMin = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Max(Emissao) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    TxtEmiMax = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Min(Vencimento) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    TxtVenMin = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Max(Vencimento) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtVenMax = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    '*******************************************
    SQL = "SELECT Min(Pagamento) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtPgtMin = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Max(Pagamento) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtPgtMax = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Min(Entrada) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEntMin = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Max(Entrada) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Emissao <=" + MSqlDat(TblWorkEmp("Data"))
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEntMax = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    '*******************************************
    TxtApos = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub OptAberto_Click(Value As Integer)
    LblPgto.Visible = False
    LblPgtoA.Visible = False
    TxtPgtMin.Visible = False
    TxtPgtMax.Visible = False
    '****************************************************************************************************************************
    CarregaDatas
    LimpaLista (0)
    '****************************************************************************************************************************
End Sub
Private Sub OptBaixado_Click(Value As Integer)
    LblPgto.Visible = True
    LblPgtoA.Visible = True
    TxtPgtMin.Visible = True
    TxtPgtMax.Visible = True
    '****************************************************************************************************************************
    CarregaDatas
    LimpaLista (0)
    '****************************************************************************************************************************
End Sub
Private Sub OptGeral_Click(Value As Integer)
    LblPgto.Visible = False
    LblPgtoA.Visible = False
    TxtPgtMin.Visible = False
    TxtPgtMax.Visible = False
    '****************************************************************************************************************************
    CarregaDatas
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
Private Sub TxtRegMin_GotFocus()
    TxtRegMin.SelStart = 0
    TxtRegMin.SelLength = Len(TxtRegMin)
End Sub
Private Sub TxtRegMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "-" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtRegMin_LostFocus()
     TxtRegMin = PFormat(TxtRegMin, "##########")
End Sub
Private Sub TxtRegMax_GotFocus()
    TxtRegMax.SelStart = 0
    TxtRegMax.SelLength = Len(TxtRegMax)
End Sub
Private Sub TxtRegMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "-" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtRegMax_LostFocus()
    TxtRegMax = PFormat(TxtRegMax, "##########")
End Sub
'*********************************************************************************************************************************
Private Sub TxtEmiMin_GotFocus()
    TxtEmiMin.SelStart = 0
    TxtEmiMin.SelLength = Len(TxtEmiMin)
End Sub
Private Sub TxtEmiMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiMin_LostFocus()
     TxtEmiMin = PFormat(TxtEmiMin, "##/##/####")
End Sub
Private Sub TxtEmiMax_GotFocus()
    TxtEmiMax.SelStart = 0
    TxtEmiMax.SelLength = Len(TxtEmiMax)
End Sub
Private Sub TxtEmiMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiMax_LostFocus()
    TxtEmiMax = PFormat(TxtEmiMax, "##/##/####")
End Sub
'*********************************************************************************************************************************
Private Sub TxtVenMin_GotFocus()
    TxtVenMin.SelStart = 0
    TxtVenMin.SelLength = Len(TxtVenMin)
End Sub
Private Sub TxtVenMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVenMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtVenMin_LostFocus()
     TxtVenMin = PFormat(TxtVenMin, "##/##/####")
End Sub
Private Sub TxtVenMax_GotFocus()
    TxtVenMax.SelStart = 0
    TxtVenMax.SelLength = Len(TxtVenMax)
End Sub
Private Sub TxtVenMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVenMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtVenMax_LostFocus()
    TxtVenMax = PFormat(TxtVenMax, "##/##/####")
End Sub
'*********************************************************************************************************************************
Private Sub TxtEntMin_GotFocus()
    TxtEntMin.SelStart = 0
    TxtEntMin.SelLength = Len(TxtEntMin)
End Sub
Private Sub TxtEntMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEntMin_LostFocus()
     TxtEntMin = PFormat(TxtEntMin, "##/##/####")
End Sub
Private Sub TxtEntMax_GotFocus()
    TxtEntMax.SelStart = 0
    TxtEntMax.SelLength = Len(TxtEntMax)
End Sub
Private Sub TxtEntMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEntMax_LostFocus()
    TxtEntMax = PFormat(TxtEntMax, "##/##/####")
End Sub
'*********************************************************************************************************************************
Private Sub TxtPgtMin_GotFocus()
    TxtPgtMin.SelStart = 0
    TxtPgtMin.SelLength = Len(TxtPgtMin)
End Sub
Private Sub TxtPgtMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPgtMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtPgtMin_LostFocus()
     TxtPgtMin = PFormat(TxtPgtMin, "##/##/####")
End Sub
Private Sub TxtPgtMax_GotFocus()
    TxtPgtMax.SelStart = 0
    TxtPgtMax.SelLength = Len(TxtPgtMax)
End Sub
Private Sub TxtPgtMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPgtMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtPgtMax_LostFocus()
    TxtPgtMax = PFormat(TxtPgtMax, "##/##/####")
End Sub
'*********************************************************************************************************************************
Private Sub TxtApos_GotFocus()
    TxtApos.SelStart = 0
    TxtApos.SelLength = Len(TxtApos)
End Sub
Private Sub TxtApos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtApos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": LimpaLista (0): Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtApos_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtApos: Mascara: TxtApos = MascRet
End Sub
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
    '****************************************************************************************************************************
    If Index = 7 Then
        CmdImpOK.Enabled = False
    End If
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
    If Indice = 72 Then
        CmdImpOK.Enabled = False
    End If
    '****************************************************************************************************************************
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
        If Itens > 999 Then
            CarregaSqlLdr (Index)
        End If
        CarregaLista (Index + 1)
    End If
End Sub
Function CarregaLista(ByVal Index As Integer)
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
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Fantasia AS Nome" + Chr(13)
        SQL = SQL + " FROM CobDoc P,CadEmpresa V" + Chr(13)
        SQL = SQL + " WHERE P.Loja = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada BETWEEN " + MSqlDat(TxtEntMin) + " AND " + MSqlDat(TxtEntMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada <=" + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   P.Emissao BETWEEN " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
        SQL = SQL + " AND   P.Vencimento BETWEEN " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
        If OptAberto.Value = True Then
           SQL = SQL + " AND   (P.PagamentoFlag = " + MSqlStr("00000000") + " OR " + " P.Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
        End If
        If OptBaixado.Value = True Then
            SQL = SQL + " AND   P.Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Fantasia"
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
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CobDoc P,CobDocTipo V" + Chr(13)
        SQL = SQL + " WHERE P.Especie = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada BETWEEN " + MSqlDat(TxtEntMin) + " AND " + MSqlDat(TxtEntMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada <=" + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   P.Emissao BETWEEN " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
        SQL = SQL + " AND   P.Vencimento BETWEEN " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Loja") + Chr(13)
        If OptAberto.Value = True Then
           SQL = SQL + " AND   (P.PagamentoFlag = " + MSqlStr("00000000") + " OR " + " P.Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
        End If
        If OptBaixado.Value = True Then
            SQL = SQL + " AND   P.Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Nome"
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
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CobDoc P,CobCobrador V" + Chr(13)
        SQL = SQL + " WHERE P.Cobrador = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada BETWEEN " + MSqlDat(TxtEntMin) + " AND " + MSqlDat(TxtEntMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada <=" + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   P.Emissao BETWEEN " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
        SQL = SQL + " AND   P.Vencimento BETWEEN " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Loja") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Especie") + Chr(13)
        If OptAberto.Value = True Then
           SQL = SQL + " AND   (P.PagamentoFlag = " + MSqlStr("00000000") + " OR " + " P.Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
        End If
        If OptBaixado.Value = True Then
            SQL = SQL + " AND   P.Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Nome"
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
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CobDoc P,CobBanco V" + Chr(13)
        SQL = SQL + " WHERE P.Banco = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada BETWEEN " + MSqlDat(TxtEntMin) + " AND " + MSqlDat(TxtEntMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada <=" + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   P.Emissao BETWEEN " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
        SQL = SQL + " AND   P.Vencimento BETWEEN " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Loja") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Especie") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Cobrador") + Chr(13)
        If OptAberto.Value = True Then
           SQL = SQL + " AND   (P.PagamentoFlag = " + MSqlStr("00000000") + " OR " + " P.Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
        End If
        If OptBaixado.Value = True Then
            SQL = SQL + " AND   P.Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Nome"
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
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CobDoc P,CobAlinea V" + Chr(13)
        SQL = SQL + " WHERE P.Alinea = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada BETWEEN " + MSqlDat(TxtEntMin) + " AND " + MSqlDat(TxtEntMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada <=" + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   P.Emissao BETWEEN " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
        SQL = SQL + " AND   P.Vencimento BETWEEN " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Loja") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Especie") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Cobrador") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "P.Banco") + Chr(13)
        If OptAberto.Value = True Then
           SQL = SQL + " AND   (P.PagamentoFlag = " + MSqlStr("00000000") + " OR " + " P.Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
        End If
        If OptBaixado.Value = True Then
            SQL = SQL + " AND   P.Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Nome"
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
    If Index = 6 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " 'LIMITE : '||TO_CHAR(V.Limite,'99999990.00') AS Nome" + Chr(13)
        SQL = SQL + " FROM CobDoc P,CadCliente F,CadClienteTipo V" + Chr(13)
        SQL = SQL + " WHERE P.Cartao = F.Cartao" + Chr(13)
        SQL = SQL + " AND   F.Tipo = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada BETWEEN " + MSqlDat(TxtEntMin) + " AND " + MSqlDat(TxtEntMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada <=" + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   P.Emissao BETWEEN " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
        SQL = SQL + " AND   P.Vencimento BETWEEN " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Loja") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Especie") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Cobrador") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "P.Banco") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "P.Alinea") + Chr(13)
        If OptAberto.Value = True Then
           SQL = SQL + " AND   (P.PagamentoFlag = " + MSqlStr("00000000") + " OR " + " P.Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
        End If
        If OptBaixado.Value = True Then
            SQL = SQL + " AND   P.Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " 'LIMITE : '||TO_CHAR(V.Limite,'99999990.00')"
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
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 7 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Cartao AS Codigo," + Chr(13)
        SQL = SQL + " NVL(V.Nome,' ') AS Nome" + Chr(13)
        SQL = SQL + " FROM CobDoc P,CadCliente V" + Chr(13)
        SQL = SQL + " WHERE P.Cartao = V.Cartao" + Chr(13)
        SQL = SQL + " AND   P.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada BETWEEN " + MSqlDat(TxtEntMin) + " AND " + MSqlDat(TxtEntMax) + Chr(13)
        SQL = SQL + " AND   P.Entrada <=" + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   P.Emissao BETWEEN " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
        SQL = SQL + " AND   P.Vencimento BETWEEN " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Loja") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Especie") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Cobrador") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "P.Banco") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "P.Alinea") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "V.Tipo") + Chr(13)
        If OptAberto.Value = True Then
           SQL = SQL + " AND   (P.PagamentoFlag = " + MSqlStr("00000000") + " OR " + " P.Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
        End If
        If OptBaixado.Value = True Then
            SQL = SQL + " AND   P.Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Cartao," + Chr(13)
        SQL = SQL + " V.Nome"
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
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '****************************************************************************************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Function
Function CarregaSqlLdr(ByVal Index As Integer)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".Filtro" + LstNom(Index) + "Tmp"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".Filtro" + LstNom(Index) + "Tmp" + Chr(13)
    SQL = SQL + " (" + LstNom(Index) + "   VARCHAR2(" + CStr(LstTam(Index)) + "))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '************************************************************************************************************************
    Call SqlLdrCtl(UsuarioOracle, "Filtro" + LstNom(Index) + "Tmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '************************************************************************************************************************
    For A = 0 To Lista(Index).ListCount - 1
        If Lista(Index).Selected(A) = True Then
            Print #SqlLdrBuf, Trim(Right(Lista(Index).List(A), LstTam(Index)))
        End If
    Next A
    '************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '************************************************************************************************************************
    SQL = " CREATE INDEX IX_" + LstNom(Index) + " ON " + UsuarioOracle + ".Filtro" + LstNom(Index) + "Tmp (" + LstNom(Index) + ") COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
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
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 100
    Termometro.Visible = True
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".CobDocRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    Termometro.Value = 1
    '************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Emissao      DATE        ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    For A = 1 To LstMax
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
        SQL = SQL + " (Empresa,Emissao,Filtro)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Left("Empresa:" + PLstSel("T", Lista(A), LstTam(A), "R", True), 2048)) + ")"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
    Next A
    '****************************************************************************************************************************
    Termometro.Value = 15
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos..."
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + "." + "CobDocRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = 30
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + "." + "CobDocRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  CobDoc  " + Chr(13)
    SQL = SQL + " WHERE Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
    SQL = SQL + " AND   Entrada BETWEEN " + MSqlDat(TxtEntMin) + " AND " + MSqlDat(TxtEntMax) + Chr(13)
    SQL = SQL + " AND   Entrada <=" + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " AND   Emissao BETWEEN " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
    SQL = SQL + " AND   Vencimento BETWEEN " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "Loja") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "Especie") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "Cobrador") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "Banco") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "Alinea") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(7), LstTam(7), "R", True, "Cartao") + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + " AND   (PagamentoFlag = " + MSqlStr("00000000") + " OR " + " Pagamento > " + MSqlDat(TxtApos) + ")" + Chr(13)
    End If
    If OptBaixado.Value = True Then
        SQL = SQL + " AND   Pagamento BETWEEN " + MSqlDat(TxtPgtMin) + " AND " + MSqlDat(TxtApos) + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = 40
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CobDocRel_Proc ON " + UsuarioOracle + ".CobDocRel (Registro,Devedor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CobDocRel_Pgto ON " + UsuarioOracle + ".CobDocRel (Pagamento,Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CobDocRel_Flag ON " + UsuarioOracle + ".CobDocRel (PagamentoFlag,Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = 50
    '****************************************************************************************************************************
    Me.Caption = "Desconsiderando Pagamentos..."
    '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + "." + "CobDocRel SET " + Chr(13)
    SQL = SQL + " Pagamento = Null ," + Chr(13)
    SQL = SQL + " PagamentoFlag = " + MSqlStr("00000000") + Chr(13)
    SQL = SQL + " WHERE Pagamento > " + MSqlDat(TxtApos)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If OptAberto.Value = True Then
        SQL = " DELETE " + UsuarioOracle + "." + "CobDocRel " + Chr(13)
        SQL = SQL + " WHERE PagamentoFlag <> " + MSqlStr("00000000")
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If OptBaixado.Value = True Then
        SQL = " DELETE " + UsuarioOracle + "." + "CobDocRel " + Chr(13)
        SQL = SQL + " WHERE Pagamento < " + MSqlDat(TxtPgtMin) + Chr(13)
        SQL = SQL + " OR    Pagamento > " + MSqlDat(TxtPgtMax)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Termometro.Value = 100
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Titulo = Trim(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 1, 40))
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = "Relação de Documentos - " + Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
