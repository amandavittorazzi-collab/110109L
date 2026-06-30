VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmEstRelGems 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação do Cadastro de Gems (SEM PRODUTO)"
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
   Icon            =   "FrmEstRelGems.frx":0000
   LinkTopic       =   "Form1"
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
         TabIndex        =   11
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
            TabIndex        =   19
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
            TabIndex        =   17
            Top             =   600
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   15
            Top             =   240
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   13
            Top             =   240
            Width           =   1100
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   192
            Left            =   2592
            TabIndex        =   18
            Top             =   600
            Width           =   108
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Registro :"
            Height          =   216
            Left            =   108
            TabIndex        =   16
            Top             =   600
            Width           =   696
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2595
            TabIndex        =   14
            Top             =   270
            Width           =   105
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Data:"
            Height          =   195
            Left            =   105
            TabIndex        =   12
            Top             =   270
            Width           =   390
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   90
         Picture         =   "FrmEstRelGems.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   20
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5160
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   90
         Picture         =   "FrmEstRelGems.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   53
         Top             =   5800
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmEstRelGems.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   54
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
         Begin VB.CheckBox ChkAnaProd 
            Caption         =   "Analisar Produto"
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
            TabIndex        =   56
            Top             =   2460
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
            TabIndex        =   55
            Top             =   2460
            Width           =   2115
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   405
            Left            =   45
            TabIndex        =   3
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
               TabIndex        =   4
               Top             =   150
               Width           =   1480
            End
            Begin VB.OptionButton OptConferido 
               Caption         =   "Não Conferidos"
               Height          =   210
               Index           =   1
               Left            =   1900
               TabIndex        =   5
               Top             =   150
               Width           =   1500
            End
            Begin VB.OptionButton OptConferido 
               Caption         =   "Geral"
               Height          =   210
               Index           =   2
               Left            =   3500
               TabIndex        =   6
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
            Height          =   2040
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
         Begin Threed.SSFrame SSFrame5 
            Height          =   405
            Left            =   45
            TabIndex        =   7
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
               TabIndex        =   10
               Top             =   150
               Value           =   -1  'True
               Width           =   700
            End
            Begin VB.OptionButton OptEfetivado 
               Caption         =   "Não Efetivados"
               Height          =   210
               Index           =   1
               Left            =   1900
               TabIndex        =   9
               Top             =   150
               Width           =   1500
            End
            Begin VB.OptionButton OptEfetivado 
               Caption         =   "Efetivados Estoque"
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   8
               Top             =   150
               Width           =   1700
            End
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6735
         Left            =   4650
         TabIndex        =   21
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
            Left            =   2400
            Picture         =   "FrmEstRelGems.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   44
            ToolTipText     =   "Classificar"
            Top             =   3800
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   2725
            Picture         =   "FrmEstRelGems.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   45
            Top             =   3800
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   3050
            Picture         =   "FrmEstRelGems.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   46
            Top             =   3800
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
            Height          =   1410
            Index           =   4
            Left            =   3400
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   38
            Top             =   2300
            Width           =   3350
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   6400
            Picture         =   "FrmEstRelGems.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   41
            ToolTipText     =   "Filtrar"
            Top             =   1990
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   6075
            Picture         =   "FrmEstRelGems.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   40
            Top             =   1990
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   5750
            Picture         =   "FrmEstRelGems.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   39
            ToolTipText     =   "Classificar"
            Top             =   1990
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
            Height          =   1635
            Index           =   5
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   43
            Top             =   4100
            Width           =   3350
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
            Height          =   1635
            Index           =   6
            Left            =   3400
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   48
            Top             =   4100
            Width           =   3350
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   63
            Left            =   6400
            Picture         =   "FrmEstRelGems.frx":4364
            Style           =   1  'Graphical
            TabIndex        =   51
            ToolTipText     =   "Filtrar"
            Top             =   3800
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   62
            Left            =   6075
            Picture         =   "FrmEstRelGems.frx":4C2E
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   3800
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   61
            Left            =   5750
            Picture         =   "FrmEstRelGems.frx":54F8
            Style           =   1  'Graphical
            TabIndex        =   49
            ToolTipText     =   "Classificar"
            Top             =   3800
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   2400
            Picture         =   "FrmEstRelGems.frx":5DC2
            Style           =   1  'Graphical
            TabIndex        =   34
            ToolTipText     =   "Classificar"
            Top             =   1990
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   2725
            Picture         =   "FrmEstRelGems.frx":668C
            Style           =   1  'Graphical
            TabIndex        =   35
            Top             =   1990
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   3050
            Picture         =   "FrmEstRelGems.frx":6F56
            Style           =   1  'Graphical
            TabIndex        =   36
            ToolTipText     =   "Filtrar"
            Top             =   1990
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
            Height          =   1410
            Index           =   3
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   33
            Top             =   2300
            Width           =   3350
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
            Height          =   1410
            Index           =   2
            Left            =   3400
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   28
            Top             =   500
            Width           =   3350
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   2400
            Picture         =   "FrmEstRelGems.frx":7820
            Style           =   1  'Graphical
            TabIndex        =   24
            ToolTipText     =   "Classificar"
            Top             =   180
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   2725
            Picture         =   "FrmEstRelGems.frx":80EA
            Style           =   1  'Graphical
            TabIndex        =   25
            Top             =   180
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   3050
            Picture         =   "FrmEstRelGems.frx":89B4
            Style           =   1  'Graphical
            TabIndex        =   26
            ToolTipText     =   "Filtrar"
            Top             =   180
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
            Height          =   1410
            Index           =   1
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   23
            Top             =   500
            Width           =   3350
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmEstRelGems.frx":927E
            Style           =   1  'Graphical
            TabIndex        =   31
            Top             =   180
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmEstRelGems.frx":9B48
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   180
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmEstRelGems.frx":A412
            Style           =   1  'Graphical
            TabIndex        =   29
            ToolTipText     =   "Classificar"
            Top             =   180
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
            Left            =   3400
            TabIndex        =   37
            Top             =   2000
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
            Left            =   60
            TabIndex        =   42
            Top             =   3800
            Width           =   2300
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
            Left            =   3400
            TabIndex        =   47
            Top             =   3800
            Width           =   2300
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
            Left            =   60
            TabIndex        =   32
            Top             =   2000
            Width           =   2300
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
            Left            =   3400
            TabIndex        =   27
            Top             =   195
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
            Height          =   312
            Index           =   1
            Left            =   60
            TabIndex        =   22
            Top             =   190
            Width           =   2300
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmEstRelGems.frx":ACDC
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmEstRelGems.frx":B5A6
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
            TabIndex        =   52
            Top             =   5840
            Width           =   6700
         End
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
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   120
         Top             =   4800
         Visible         =   0   'False
         Width           =   4395
         _ExtentX        =   7752
         _ExtentY        =   450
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
         Picture         =   "FrmEstRelGems.frx":BE70
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "FrmEstRelGems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'*********************************************************************************************************************************
Dim ListaClass(6) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(6) As Integer
Dim LstMax As Integer
Dim LstNom(6) As String
Dim LstTam(6) As Integer
Dim Titulo As String
Private Sub Form_Load()
    '************************************************************************************************************************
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
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":         LstTam(LstMax) = 2       '1
    LstMax = LstMax + 1: LstNom(LstMax) = "TipoGems":        LstTam(LstMax) = 1       '2
    LstMax = LstMax + 1: LstNom(LstMax) = "Cfop":            LstTam(LstMax) = 4       '3
    LstMax = LstMax + 1: LstNom(LstMax) = "TipoMovimento":   LstTam(LstMax) = 3       '4
    LstMax = LstMax + 1: LstNom(LstMax) = "Usuario":         LstTam(LstMax) = 30      '5
    LstMax = LstMax + 1: LstNom(LstMax) = "Emitente":        LstTam(LstMax) = 7       '6
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + (LstNom(A)))
    Next A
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
       FrmEstRelGemsProd.ChkAnaProd.Value = 0
       FrmEstRelGemsProd.Show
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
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
    SQL = "DROP TABLE " + UsuarioOracle + ".EstGemsRel"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 4
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".EstGemsRel AS " + Chr(13)
    SQL = SQL + " SELECT * FROM EstGems" + Chr(13)
    SQL = SQL + " WHERE Registro IN(" + Chr(13)
    SQL = SQL + "                   SELECT M.Registro FROM EstGems M" + Chr(13)
    SQL = SQL + "                   WHERE M.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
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
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.TipoGems") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Cfop") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.TipoMovimento") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "NVL(M.UsuarioCadastro,'NÃO DEFINIDO')") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "M.DocumentoEmitente") + Chr(13)
    SQL = SQL + "                   GROUP BY M.Registro" + Chr(13)
    SQL = SQL + "                 )"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 6
    '******************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + UsuarioOracle + ".EstGemsRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = 8
    '****************************************************************************************************************************
    Me.Caption = "Criando Tabela RelObs"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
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
