VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUPROGRESS.OCX"
Begin VB.Form FrmCafRelsBens 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação da Movimentação de Produtos e Estoques"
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
   Icon            =   "FrmCafRelsBens.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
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
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmCafRelsBens.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmCafRelsBens.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   48
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmCafRelsBens.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   49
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
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   2850
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   5027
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
            Height          =   2370
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   300
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4600
         TabIndex        =   21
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
            Height          =   1020
            Index           =   1
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   23
            Top             =   465
            Width           =   2900
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   2630
            Picture         =   "FrmCafRelsBens.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   26
            ToolTipText     =   "Filtrar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   2300
            Picture         =   "FrmCafRelsBens.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   25
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   1970
            Picture         =   "FrmCafRelsBens.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   24
            ToolTipText     =   "Classificar"
            Top             =   135
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   2
            Left            =   3000
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   28
            Top             =   465
            Width           =   3750
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmCafRelsBens.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   29
            ToolTipText     =   "Classificar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmCafRelsBens.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmCafRelsBens.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   31
            ToolTipText     =   "Filtrar"
            Top             =   135
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   2220
            Index           =   5
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   40
            Top             =   3345
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   51
            Left            =   5760
            Picture         =   "FrmCafRelsBens.frx":4364
            Style           =   1  'Graphical
            TabIndex        =   41
            ToolTipText     =   "Classificar"
            Top             =   3015
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   6090
            Picture         =   "FrmCafRelsBens.frx":4C2E
            Style           =   1  'Graphical
            TabIndex        =   42
            Top             =   3015
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   6405
            Picture         =   "FrmCafRelsBens.frx":54F8
            Style           =   1  'Graphical
            TabIndex        =   43
            Top             =   3015
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   6400
            Picture         =   "FrmCafRelsBens.frx":5DC2
            Style           =   1  'Graphical
            TabIndex        =   46
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   6075
            Picture         =   "FrmCafRelsBens.frx":668C
            Style           =   1  'Graphical
            TabIndex        =   45
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   5750
            Picture         =   "FrmCafRelsBens.frx":6F56
            Style           =   1  'Graphical
            TabIndex        =   44
            ToolTipText     =   "Classificar"
            Top             =   1520
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   4
            Left            =   3000
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   38
            Top             =   1870
            Width           =   3750
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   2630
            Picture         =   "FrmCafRelsBens.frx":7820
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   2300
            Picture         =   "FrmCafRelsBens.frx":80EA
            Style           =   1  'Graphical
            TabIndex        =   35
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   1970
            Picture         =   "FrmCafRelsBens.frx":89B4
            Style           =   1  'Graphical
            TabIndex        =   34
            ToolTipText     =   "Classificar"
            Top             =   1520
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   3
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   33
            Top             =   1870
            Width           =   2900
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(1)"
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
            Index           =   1
            Left            =   60
            TabIndex        =   22
            Top             =   120
            Width           =   1900
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(2)"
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
            Index           =   2
            Left            =   3000
            TabIndex        =   27
            Top             =   120
            Width           =   2750
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(5)"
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
            Index           =   5
            Left            =   60
            TabIndex        =   39
            Top             =   3000
            Width           =   5700
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(4)"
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
            Index           =   4
            Left            =   3000
            TabIndex        =   37
            Top             =   1510
            Width           =   2750
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmCafRelsBens.frx":927E
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmCafRelsBens.frx":9B48
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(3)"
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
            Height          =   320
            Index           =   3
            Left            =   60
            TabIndex        =   32
            Top             =   1510
            Width           =   1900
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
            TabIndex        =   47
            Top             =   5800
            Width           =   6700
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   100
         Top             =   4920
         Visible         =   0   'False
         Width           =   4400
         _ExtentX        =   7752
         _ExtentY        =   450
         BackColor       =   12632256
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmCafRelsBens.frx":A412
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   465
         Left            =   90
         TabIndex        =   3
         Top             =   3000
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7761
         _ExtentY        =   820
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
            Index           =   0
            Left            =   120
            TabIndex        =   4
            Top             =   180
            Width           =   855
            _Version        =   65536
            _ExtentX        =   1508
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Aberto"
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
            Font3D          =   1
         End
         Begin Threed.SSOption OptAberto 
            Height          =   225
            Index           =   1
            Left            =   1700
            TabIndex        =   5
            Top             =   180
            Width           =   1125
            _Version        =   65536
            _ExtentX        =   1984
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Baixado"
            ForeColor       =   32768
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
         Begin Threed.SSOption OptAberto 
            Height          =   225
            Index           =   2
            Left            =   3390
            TabIndex        =   6
            Top             =   180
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
            Font3D          =   1
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   1095
         Left            =   90
         TabIndex        =   7
         Top             =   3600
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   1931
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
         Begin VB.TextBox TxtBaseMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   9
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtBaseMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   11
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtAquMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   15
            Top             =   450
            Width           =   1400
         End
         Begin VB.TextBox TxtAquMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   13
            Top             =   450
            Width           =   1400
         End
         Begin VB.TextBox TxtBaiMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   20
            Top             =   750
            Width           =   1400
         End
         Begin VB.TextBox TxtBaiMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   17
            Top             =   750
            Width           =   1400
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Data Base :"
            Height          =   210
            Left            =   105
            TabIndex        =   8
            Top             =   150
            Width           =   840
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   10
            Top             =   150
            Width           =   120
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   14
            Top             =   450
            Width           =   120
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Aquisição :"
            Height          =   210
            Left            =   105
            TabIndex        =   12
            Top             =   450
            Width           =   810
         End
         Begin VB.Label LblBaixaA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   18
            Top             =   750
            Width           =   120
         End
         Begin VB.Label LblBaixa 
            AutoSize        =   -1  'True
            Caption         =   "Baixa :"
            Height          =   210
            Left            =   105
            TabIndex        =   16
            Top             =   750
            Width           =   495
         End
      End
   End
End
Attribute VB_Name = "FrmCafRelsBens"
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
Dim ListaClass(6) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(6) As Integer
Dim LstMax As Integer
Dim LstNom(6) As String
Dim LstTam(6) As Integer
Dim Titulo As String
'****************************************************************************************************************************
Dim MesAnoBase
'****************************************************************************************************************************
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LblBaixa.Visible = False
    LblBaixaA.Visible = False
    TxtBaiMin.Visible = False
    TxtBaiMax.Visible = False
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
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":        LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Classe":         LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "CCusto":         LstTam(LstMax) = 5
    LstMax = LstMax + 1: LstNom(LstMax) = "Local":          LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Grupo":          LstTam(LstMax) = 7
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    LblData.Visible = False
    TxtData.Visible = False
    FraData.Height = 1395
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaDatas()
    TxtBaseMin = ""
    TxtBaseMax = ""
    TxtAquMin = ""
    TxtAquMax = ""
    TxtBaiMin = ""
    TxtBaiMax = ""
    TxtApos = ""
    '*******************************************
    Screen.MousePointer = vbHourglass
    '*******************************************
    On Error Resume Next
    '*******************************************
    SQL = "SELECT Min(DataBase) FROM CafBens"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtBaseMin = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Max(DataBase) FROM CafBens"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtBaseMax = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Min(Aquisicao) FROM CafBens"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtAquMin = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Max(Aquisicao) FROM CafBens"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtAquMax = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Min(DataBaixa) FROM CafBens"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtBaiMin = TblCons(0)
    Set TblCons = Nothing
    '*******************************************
    SQL = "SELECT Max(DataBaixa) FROM CafBens"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtBaiMax = TblCons(0)
    TxtApos = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub Relatorios()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim Rel(99)                                                                As String
    Dim RemMax                                                                 As Integer
    '****************************************************************************************************************************
    RemMax = 0
    '****************************************************************************************************************************
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Cadastro de Bens                        ", 40) + "CafBens_X.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Cadastro de Bens por Ccusto             ", 40) + "CafBensCcusto.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Cadastro de Bens por Grupo              ", 40) + "CafBensGrupo.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Cadastro de Bens por Local              ", 40) + "CafBensLocal.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Calc. Depr. Conferencia Resumido        ", 40) + "CafBensCalculoRes.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Calculo Depreciação Conferencia         ", 40) + "CafBensCALCULO.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Declaração de Empenho                   ", 40) + "CafBensEmpenho.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Bens a Baixar              ", 40) + "CafBensBaixar.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Conferencia                ", 40) + "CafBensConf.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Conferencia Sintetica      ", 40) + "CafBensConfSint.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de ConferenciaII              ", 40) + "CafBensConferencia.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Inventario de Bens         ", 40) + "CafBensInventario.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Valores Atuais por Loja    ", 40) + "CafBensVrAtual.rpt"
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    If ArquivExiste(Arq) Then Kill Arq
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Open Arq For Output As #1
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    Print #1, Tit
    '****************************************************************************************************************************
    For ALoop = 1 To RemMax - 1
        For BLoop = ALoop + 1 To RemMax
            If Rel(ALoop) > Rel(BLoop) Then
                SWAP Rel(ALoop), Rel(BLoop)
            End If
        Next BLoop
    Next ALoop
    '****************************************************************************************************************************
    For ALoop = 1 To RemMax
        Print #1, Rel(ALoop)
    Next ALoop
    Close #1
    '****************************************************************************************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Open Arq For Input As #1
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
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
Private Sub OptAberto_Click(Index As Integer, Value As Integer)
    LimpaLista (0)
    If Index = 0 Then
        LblBaixa.Visible = False
        LblBaixaA.Visible = False
        TxtBaiMin.Visible = False
        TxtBaiMax.Visible = False
    End If
    If Index = 1 Then
        LblBaixa.Visible = True
        LblBaixaA.Visible = True
        TxtBaiMin.Visible = True
        TxtBaiMax.Visible = True
    End If
    If Index = 2 Then
        LblBaixa.Visible = False
        LblBaixaA.Visible = False
        TxtBaiMin.Visible = False
        TxtBaiMax.Visible = False
    End If
    CmdFiltro.SetFocus
End Sub
Private Sub TxtBaseMin_GotFocus()
    TxtBaseMin.SelStart = 0
    TxtBaseMin.SelLength = Len(TxtBaseMin)
End Sub
Private Sub TxtBaseMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtBaseMin_LostFocus()
     TxtBaseMin = PFormat(TxtBaseMin, "##/##/####")
    CalcMesAno
End Sub
Private Sub TxtBaseMax_GotFocus()
    TxtBaseMax.SelStart = 0
    TxtBaseMax.SelLength = Len(TxtBaseMax)
End Sub
Private Sub TxtBaseMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtBaseMax_LostFocus()
    TxtBaseMax = PFormat(TxtBaseMax, "##/##/####")
    CalcMesAno
End Sub
Private Sub TxtAquMin_GotFocus()
    TxtAquMin.SelStart = 0
    TxtAquMin.SelLength = Len(TxtAquMin)
End Sub
Private Sub TxtAquMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAquMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtAquMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtAquMin: Mascara: TxtAquMin = MascRet
End Sub
Private Sub TxtAquMax_GotFocus()
    TxtAquMax.SelStart = 0
    TxtAquMax.SelLength = Len(TxtAquMax)
End Sub
Private Sub TxtAquMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAquMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtAquMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtAquMax: Mascara: TxtAquMax = MascRet
End Sub
Private Sub TxtBaiMin_GotFocus()
    TxtBaiMin.SelStart = 0
    TxtBaiMin.SelLength = Len(TxtBaiMin)
End Sub
Private Sub TxtBaiMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaiMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtBaiMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtBaiMin: Mascara: TxtBaiMin = MascRet
End Sub
Private Sub TxtBaiMax_GotFocus()
    TxtBaiMax.SelStart = 0
    TxtBaiMax.SelLength = Len(TxtBaiMax)
End Sub
Private Sub TxtBaiMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaiMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtBaiMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtBaiMax: Mascara: TxtBaiMax = MascRet
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Menu\Menu.Vbp")) Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbInformation, "Atenção ! ! !"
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
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    For ALoopLst = LstMax To 1 Step -1
        If Index = ALoopLst Then Exit For
        Lista(ALoopLst).Clear
        '************************************************************************************************************************
        CmdLista(ALoopLst * 10 + 0).Enabled = False
        '************************************************************************************************************************
        CmdLista(ALoopLst * 10 + 1).Enabled = False
        CmdLista(ALoopLst * 10 + 2).Enabled = False: CmdLista(ALoopLst * 10 + 2).Picture = ImgLista(0).Picture
        CmdLista(ALoopLst * 10 + 3).Enabled = False
        '************************************************************************************************************************
        CmdLista(ALoopLst * 10 + 0).ToolTipText = "Buscar"
        CmdLista(ALoopLst * 10 + 1).ToolTipText = "Classificar"
        CmdLista(ALoopLst * 10 + 2).ToolTipText = "Todos"
        CmdLista(ALoopLst * 10 + 3).ToolTipText = "Filtrar"
        '************************************************************************************************************************
        LblLista(ALoopLst).BackColor = &H8000000F
    Next ALoopLst
        CmdImpOK.Enabled = False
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
    '****************************************************************************************************************************
    LimpaLista (Index)
    '****************************************************************************************************************************
    Dim ALoop As Integer
    '****************************************************************************************************************************
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
    '****************************************************************************************************************************
    If ListaClick = True Then Exit Sub
    On Error Resume Next
    '****************************************************************************************************************************
    For ALoop = Index + 1 To LstMax
        Lista(ALoop).Clear
        LblLista(ALoop).BackColor = &H8000000F
        CmdLista(ALoop * 10 + 0).Enabled = False
        CmdLista(ALoop * 10 + 1).Enabled = False
        CmdLista(ALoop * 10 + 2).Enabled = False
        CmdLista(ALoop * 10 + 3).Enabled = False
    Next ALoop
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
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
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Fantasia AS Nome" + Chr(13)
        SQL = SQL + " FROM CafBens B," + "CadEmpresa V" + Chr(13)
        SQL = SQL + " WHERE B.Empresa = V.Codigo" + Chr(13)
        SQL = SQL + " AND   B.DataBase BETWEEN " + MSqlDat(TxtBaseMin) + " AND " + MSqlDat(TxtBaseMax) + Chr(13)
        SQL = SQL + " AND   B.Aquisicao BETWEEN " + MSqlDat(TxtAquMin) + " AND " + MSqlDat(TxtAquMax) + Chr(13)
        If OptAberto(0).Value = True Then
            SQL = SQL + " AND   B.DataBaixa IS NULL" + Chr(13)
        End If
        If OptAberto(1).Value = True Then
            SQL = SQL + " AND   B.DataBaixa BETWEEN " + MSqlDat(TxtBaiMin) + " AND " + MSqlDat(TxtBaiMax) + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção ! ! !"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CafBens B,CafClasse V" + Chr(13)
        SQL = SQL + " WHERE B.Classe = V.Codigo" + Chr(13)
        SQL = SQL + " AND   B.DataBase BETWEEN " + MSqlDat(TxtBaseMin) + " AND " + MSqlDat(TxtBaseMax) + Chr(13)
        SQL = SQL + " AND   B.Aquisicao BETWEEN " + MSqlDat(TxtAquMin) + " AND " + MSqlDat(TxtAquMax) + Chr(13)
        If OptAberto(0).Value = True Then
            SQL = SQL + " AND   B.DataBaixa IS NULL" + Chr(13)
        End If
        If OptAberto(1).Value = True Then
            SQL = SQL + " AND   B.DataBaixa BETWEEN " + MSqlDat(TxtBaiMin) + " AND " + MSqlDat(TxtBaiMax) + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção ! ! !"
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
        SQL = SQL + " FROM CafBens B,CadCCusto V" + Chr(13)
        SQL = SQL + " WHERE B.CCusto = V.Codigo" + Chr(13)
        SQL = SQL + " AND   B.DataBase BETWEEN " + MSqlDat(TxtBaseMin) + " AND " + MSqlDat(TxtBaseMax) + Chr(13)
        SQL = SQL + " AND   B.Aquisicao BETWEEN " + MSqlDat(TxtAquMin) + " AND " + MSqlDat(TxtAquMax) + Chr(13)
        If OptAberto(0).Value = True Then
            SQL = SQL + " AND   B.DataBaixa IS NULL" + Chr(13)
        End If
        If OptAberto(1).Value = True Then
            SQL = SQL + " AND   B.DataBaixa BETWEEN " + MSqlDat(TxtBaiMin) + " AND " + MSqlDat(TxtBaiMax) + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "B.Classe") + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção ! ! !"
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
        SQL = SQL + " FROM CafBens B,CafLocal V" + Chr(13)
        SQL = SQL + " WHERE B.Local = V.Codigo" + Chr(13)
        SQL = SQL + " AND   B.DataBase BETWEEN " + MSqlDat(TxtBaseMin) + " AND " + MSqlDat(TxtBaseMax) + Chr(13)
        SQL = SQL + " AND   B.Aquisicao BETWEEN " + MSqlDat(TxtAquMin) + " AND " + MSqlDat(TxtAquMax) + Chr(13)
        If OptAberto(0).Value = True Then
            SQL = SQL + " AND   B.DataBaixa IS NULL" + Chr(13)
        End If
        If OptAberto(1).Value = True Then
            SQL = SQL + " AND   B.DataBaixa BETWEEN " + MSqlDat(TxtBaiMin) + " AND " + MSqlDat(TxtBaiMax) + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "B.Classe") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "B.CCusto") + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção ! ! !"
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
        SQL = SQL + " FROM CafBens B,CafGrupo V" + Chr(13)
        SQL = SQL + " WHERE B.Grupo = V.Codigo" + Chr(13)
        SQL = SQL + " AND   B.DataBase BETWEEN " + MSqlDat(TxtBaseMin) + " AND " + MSqlDat(TxtBaseMax) + Chr(13)
        SQL = SQL + " AND   B.Aquisicao BETWEEN " + MSqlDat(TxtAquMin) + " AND " + MSqlDat(TxtAquMax) + Chr(13)
        If OptAberto(0).Value = True Then
            SQL = SQL + " AND   B.DataBaixa IS NULL" + Chr(13)
        End If
        If OptAberto(1).Value = True Then
            SQL = SQL + " AND   B.DataBaixa BETWEEN " + MSqlDat(TxtBaiMin) + " AND " + MSqlDat(TxtBaiMax) + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "B.Classe") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "B.CCusto") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "B.Local") + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção ! ! !"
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
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_Filtro" + LstNom(Index) + "Tmp"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_Filtro" + LstNom(Index) + "Tmp" + Chr(13)
    SQL = SQL + " (" + LstNom(Index) + "   VARCHAR2(" + CStr(LstTam(Index)) + "))"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    For A = 0 To Lista(Index).ListCount - 1
        If Lista(Index).Selected(A) = True Then
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_Filtro " + Chr(13)
            SQL = SQL + " SELECT " + MSqlStr(Trim(Right(Lista(Index).List(A), LstTam(Index)))) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    '************************************************************************************************************************
    SQL = " CREATE INDEX IX_" + LstNom(Index) + " ON " + "T" + UsuarioCodigo + "_Filtro" + LstNom(Index) + "Tmp (" + LstNom(Index) + ") COMPUTE STATISTICS NOLOGGING"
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
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção ! ! !"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_CafBensRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_CafBensCalcRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " DataBase      DATE        ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To LstMax
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
        SQL = SQL + " (Empresa,DataBase,Filtro)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + AspTip + TblWorkEmp("Empresa") + AspTip + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Left("Empresa:" + PLstSel("T", Lista(A), LstTam(A), "R", True), 2048)) + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_CafBensRel" + Chr(13)
    SQL = SQL + " NOLOGGING AS"
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " *" + Chr(13)
    SQL = SQL + " FROM CafBens B" + Chr(13)
    SQL = SQL + " WHERE B.DataBase BETWEEN " + MSqlDat(TxtBaseMin) + " AND " + MSqlDat(TxtBaseMax) + Chr(13)
    SQL = SQL + " AND   B.Aquisicao BETWEEN " + MSqlDat(TxtAquMin) + " AND " + MSqlDat(TxtAquMax) + Chr(13)
    If OptAberto(0).Value = True Then
        SQL = SQL + " AND   B.DataBaixa IS NULL" + Chr(13)
    End If
    If OptAberto(1).Value = True Then
        SQL = SQL + " AND   B.DataBaixa BETWEEN " + MSqlDat(TxtBaiMin) + " AND " + MSqlDat(TxtBaiMax) + Chr(13)
    End If
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "B.Classe") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "B.CCusto") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "B.Local") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "B.Grupo") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_CafBensRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    CalcMesAno
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_CafBensCalcRel" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM CafBensCalc " + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_CafBensRel)" + Chr(13)
    SQL = SQL + " AND   MesAno IN (" + MesAnoBase + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Titulo
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("CafBens_X.rpt") Then Sql_CafBens_X
    If UCase(Rpt) = UCase("CafBensCcusto.rpt") Then Sql_CafBensCcusto
    If UCase(Rpt) = UCase("CafBensGrupo.rpt") Then Sql_CafBensGrupo
    If UCase(Rpt) = UCase("CafBensLocal.rpt") Then Sql_CafBensLocal
    If UCase(Rpt) = UCase("CafBensCalculoRes.rpt") Then Sql_CafBensCalculoRes
    If UCase(Rpt) = UCase("CafBensCalculo.rpt") Then Sql_CafBensCalculo
    If UCase(Rpt) = UCase("CafBensEmpenho.rpt") Then Sql_CafBensEmpenho
    If UCase(Rpt) = UCase("CafBensBaixar.rpt") Then Sql_CafBensBaixar
    If UCase(Rpt) = UCase("CafBensConf.rpt") Then Sql_CafBensConf
    If UCase(Rpt) = UCase("CafBensConfSint.rpt") Then Sql_CafBensConfSint
    If UCase(Rpt) = UCase("CafBensConferencia.rpt") Then Sql_CafBensConferencia
    If UCase(Rpt) = UCase("CafBensInventario.rpt") Then Sql_CafBensInventario
    If UCase(Rpt) = UCase("CafBensVrAtual.rpt") Then Sql_CafBensVrAtual
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub Sql_CafBens_X()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa," + Chr(13)
    SQL = SQL + "     CafBensRel.Local," + Chr(13)
    SQL = SQL + "     CafBensRel.CCusto," + Chr(13)
    SQL = SQL + "     CafBensRel.Fornecedor," + Chr(13)
    SQL = SQL + "     CafBensRel.Documento," + Chr(13)
    SQL = SQL + "     CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "     CafBensRel.Aquisicao," + Chr(13)
    SQL = SQL + "     CafBensRel.DataBase," + Chr(13)
    SQL = SQL + "     CafBensRel.Taxa," + Chr(13)
    SQL = SQL + "     CafBensRel.VrOriginal," + Chr(13)
    SQL = SQL + "     CafBensRel.VrBase," + Chr(13)
    SQL = SQL + "     CafBensRel.UfirBase," + Chr(13)
    SQL = SQL + "     CafBensRel.VrCorrecao," + Chr(13)
    SQL = SQL + "     CafBensRel.VrDepreciacao," + Chr(13)
    SQL = SQL + "     CafBensRel.VrAtual," + Chr(13)
    SQL = SQL + "     CafBensRel.Fator," + Chr(13)
    SQL = SQL + "     CafBensRel.FornecedorNome" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.CCusto ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Fornecedor ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensCcusto()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensRel.CCusto," + Chr(13)
    SQL = SQL + "     CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "     CafBensRel.Aquisicao," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CafClasse.Nome," + Chr(13)
    SQL = SQL + "     CadCCusto.Nome" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafClasse CafClasse," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadCCusto CadCCusto" + Chr(13)
    SQL = SQL + " WHERE CafBensRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.Classe = CafClasse.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.CCusto = CadCCusto.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.CCusto ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensGrupo()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "     CafBensRel.Aquisicao," + Chr(13)
    SQL = SQL + "     CafBensRel.Grupo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CafClasse.Nome," + Chr(13)
    SQL = SQL + "     CafGrupo.Nome," + Chr(13)
    SQL = SQL + "     CafGrupo.SubGrupo" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafClasse CafClasse," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafGrupo CafGrupo" + Chr(13)
    SQL = SQL + " WHERE CafBensRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.Classe = CafClasse.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.Grupo = CafGrupo.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     CafGrupo.SubGrupo ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensLocal()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensRel.Local," + Chr(13)
    SQL = SQL + "     CafBensRel.CCusto," + Chr(13)
    SQL = SQL + "     CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CafClasse.Nome," + Chr(13)
    SQL = SQL + "     CafLocal.Nome" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafClasse CafClasse," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafLocal CafLocal" + Chr(13)
    SQL = SQL + " WHERE CafBensRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.Classe = CafClasse.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.Local = CafLocal.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Local ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensCalculoRes()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Data," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Empresa," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.MesAno," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAnteriorBase," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAnteriorBase," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAnteriorDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAnteriorDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesAquisicao," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirMesAquisicao," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesBaixa," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirMesBaixa," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesBaixaDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirMesDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAtualBase," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAtualBase," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAtualDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAtualDePr," + Chr(13)
    SQL = SQL + "     CafBens.Descricao" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensCalcRel CafBensCalcRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafBens CafBens" + Chr(13)
    SQL = SQL + " WHERE CafBensCalcRel.Registro = CafBens.Registro" + Chr(13)
    SQL = SQL + " AND   CafBensCalcRel.Classe = CafBens.Classe" + Chr(13)
    SQL = SQL + " AND   CafBensCalcRel.Empresa = CafBens.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Classe ASC," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Registro ASC," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Data ASC," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.MesAno ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensCalculo()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Data," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Empresa," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.MesAno," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAnteriorBase," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAnteriorBase," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAnteriorCorr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAnteriorCorr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAnteriorDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAnteriorDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAnteriorCdePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAnteriorCdePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesAquisicao," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirMesAquisicao," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesBaixa," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirMesBaixa," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesBaixaDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirMesBaixaDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesCorr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirMesCorr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirMesDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesCdePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirMesCdePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAtualBase," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAtualBase," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAtualCorr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAtualCorr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAtualDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAtualDePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAtualCdePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.UfirAtualCdePr," + Chr(13)
    SQL = SQL + "     CafBens.Descricao" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensCalcRel CafBensCalcRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafBens CafBens" + Chr(13)
    SQL = SQL + " WHERE CafBensCalcRel.Registro = CafBens.Registro" + Chr(13)
    SQL = SQL + " AND   CafBensCalcRel.Classe = CafBens.Classe" + Chr(13)
    SQL = SQL + " AND   CafBensCalcRel.Empresa = CafBens.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Classe ASC," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Registro ASC," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Data ASC," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.MesAno ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensEmpenho()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensRel.CCusto," + Chr(13)
    SQL = SQL + "     CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CafClasse.Nome," + Chr(13)
    SQL = SQL + "     CadCCusto.Nome" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafClasse CafClasse," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadCCusto CadCCusto" + Chr(13)
    SQL = SQL + " WHERE CafBensRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.Classe = CafClasse.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.CCusto = CadCCusto.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.CCusto ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensBaixar()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro,CafBensRel.Descricao,CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "     CafBensRel.Aquisicao," + Chr(13)
    SQL = SQL + "     CafBensRel.Taxa," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + "     CafBensRel.Aquisicao,CafBensRel.Taxa,CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensConf()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "     CafBensRel.Aquisicao," + Chr(13)
    SQL = SQL + "     CafBensRel.DataBase," + Chr(13)
    SQL = SQL + "     CafBensRel.VrOriginal," + Chr(13)
    SQL = SQL + "     CafBensRel.DataBaixa," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Registro ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensConfSint()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa," + Chr(13)
    SQL = SQL + "     CafBensRel.Documento," + Chr(13)
    SQL = SQL + "     CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "     CafBensRel.Aquisicao," + Chr(13)
    SQL = SQL + "     CafBensRel.DataBase," + Chr(13)
    SQL = SQL + "     CafBensRel.Taxa," + Chr(13)
    SQL = SQL + "     CafBensRel.VrBase," + Chr(13)
    SQL = SQL + "     CafBensRel.UfirBase," + Chr(13)
    SQL = SQL + "     CafBensRel.VrCorrecao," + Chr(13)
    SQL = SQL + "     CafBensRel.VrDepreciacao," + Chr(13)
    SQL = SQL + "     CafBensRel.UfirDepreciacao," + Chr(13)
    SQL = SQL + "     CafBensRel.VrCorrecaoDePr," + Chr(13)
    SQL = SQL + "     CafBensRel.VrAtual," + Chr(13)
    SQL = SQL + "     CafBensRel.DataBaixa," + Chr(13)
    SQL = SQL + "     CafBensRel.UfirAtual," + Chr(13)
    SQL = SQL + "     CafClasse.Nome," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafClasse CafClasse" + Chr(13)
    SQL = SQL + " WHERE CafBensRel.Classe = CafClasse.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Registro ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensConferencia()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa," + Chr(13)
    SQL = SQL + "     CafBensRel.Documento," + Chr(13)
    SQL = SQL + "     CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "     CafBensRel.Aquisicao," + Chr(13)
    SQL = SQL + "     CafBensRel.DataBase," + Chr(13)
    SQL = SQL + "     CafBensRel.Taxa," + Chr(13)
    SQL = SQL + "     CafBensRel.VrBase," + Chr(13)
    SQL = SQL + "     CafBensRel.UfirBase," + Chr(13)
    SQL = SQL + "     CafBensRel.VrCorrecao," + Chr(13)
    SQL = SQL + "     CafBensRel.VrDepreciacao," + Chr(13)
    SQL = SQL + "     CafBensRel.UfirDepreciacao," + Chr(13)
    SQL = SQL + "     CafBensRel.VrCorrecaoDePr," + Chr(13)
    SQL = SQL + "     CafBensRel.VrAtual," + Chr(13)
    SQL = SQL + "     CafBensRel.DataBaixa," + Chr(13)
    SQL = SQL + "     CafBensRel.UfirAtual," + Chr(13)
    SQL = SQL + "     CafClasse.Nome" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafClasse CafClasse" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     CafBensRel.Classe = CafClasse.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Registro ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensInventario()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "  CafBensRel.Classe," + Chr(13)
    SQL = SQL + "  CafBensRel.Descricao," + Chr(13)
    SQL = SQL + "  CafBensRel.Aquisicao," + Chr(13)
    SQL = SQL + "  CafBensRel.VrOriginal," + Chr(13)
    SQL = SQL + "  CafBensRel.VrAtual," + Chr(13)
    SQL = SQL + "  CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "  CafClasse.Nome" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafClasse CafClasse" + Chr(13)
    SQL = SQL + " WHERE CafBensRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensRel.Classe = CafClasse.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensVrAtual()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa," + Chr(13)
    SQL = SQL + "     CafBensRel.VrAtual," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     CafBensRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub CalcMesAno()
   If CDate(TxtBaseMax) > CDate(Date) Then
      BaseMax = Format(Date, "DD/MM/YYYY")
   Else
      BaseMax = Format(TxtBaseMax, "DD/MM/YYYY")
   End If
   '****************************************************************************************************************************
    MesAnoBase = ""
    Mes = Mid(TxtBaseMin, 4, 2)
    Ano = Mid(TxtBaseMin, 7, 4)
    QtdMes = 0
100
    MesAno = MFormat(Mes, "##") + "/" + MFormat(Ano, "####")
    MesAnoBase = MesAnoBase + MSqlStr(MesAno)
    If MesAno <> Mid(BaseMax, 4) Then
       Mes = Mes + 1
       If Mes = 13 Then Mes = 1: Ano = Ano + 1
       MesAnoBase = MesAnoBase + ","
       QtdMes = QtdMes + 1
       If QtdMes > 999 Then Exit Sub
       GoTo 100
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
End Sub

