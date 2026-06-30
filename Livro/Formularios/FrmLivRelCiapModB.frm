VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelCiapModB 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação do Cadastro de Ciap-Modelo B"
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
   Icon            =   "FrmLivRelCiapModB.frx":0000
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
      Begin VB.Frame FraData 
         Height          =   996
         Left            =   120
         TabIndex        =   2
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
            TabIndex        =   10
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
            TabIndex        =   8
            Top             =   600
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            TabIndex        =   6
            Top             =   240
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            TabIndex        =   4
            Top             =   240
            Width           =   1100
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   192
            Left            =   2592
            TabIndex        =   9
            Top             =   600
            Width           =   108
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Registro :"
            Height          =   216
            Left            =   108
            TabIndex        =   7
            Top             =   600
            Width           =   696
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2595
            TabIndex        =   5
            Top             =   270
            Width           =   105
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Data:"
            Height          =   195
            Left            =   105
            TabIndex        =   3
            Top             =   270
            Width           =   390
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmLivRelCiapModB.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmLivRelCiapModB.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   49
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmLivRelCiapModB.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   50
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
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   180
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   6350
         _StockProps     =   14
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
         Begin VB.Image Image1 
            Height          =   2205
            Left            =   1050
            Picture         =   "FrmLivRelCiapModB.frx":0EA8
            Stretch         =   -1  'True
            Top             =   1200
            Width           =   2205
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Controle de Crédito de ICMS do Ativo Permanente (Ciap) Modelo B"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   945
            Left            =   570
            TabIndex        =   51
            Top             =   240
            Width           =   3045
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6735
         Left            =   4650
         TabIndex        =   12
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
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   24
            Top             =   1635
            Width           =   3350
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   3060
            Picture         =   "FrmLivRelCiapModB.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   27
            ToolTipText     =   "Filtrar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   2730
            Picture         =   "FrmLivRelCiapModB.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   26
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   2400
            Picture         =   "FrmLivRelCiapModB.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   25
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
            Index           =   4
            Left            =   3450
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   29
            Top             =   1635
            Width           =   3315
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   6400
            Picture         =   "FrmLivRelCiapModB.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   32
            ToolTipText     =   "Filtrar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   6075
            Picture         =   "FrmLivRelCiapModB.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   31
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   5750
            Picture         =   "FrmLivRelCiapModB.frx":4364
            Style           =   1  'Graphical
            TabIndex        =   30
            ToolTipText     =   "Classificar"
            Top             =   1305
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmLivRelCiapModB.frx":4C2E
            Style           =   1  'Graphical
            TabIndex        =   20
            ToolTipText     =   "Classificar"
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmLivRelCiapModB.frx":54F8
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmLivRelCiapModB.frx":5DC2
            Style           =   1  'Graphical
            TabIndex        =   22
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
            Index           =   2
            Left            =   3450
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   19
            Top             =   540
            Width           =   3315
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   2400
            Picture         =   "FrmLivRelCiapModB.frx":668C
            Style           =   1  'Graphical
            TabIndex        =   15
            ToolTipText     =   "Classificar"
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   2730
            Picture         =   "FrmLivRelCiapModB.frx":6F56
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   178
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   3060
            Picture         =   "FrmLivRelCiapModB.frx":7820
            Style           =   1  'Graphical
            TabIndex        =   17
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
            TabIndex        =   14
            Top             =   540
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
            Height          =   960
            Index           =   5
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   34
            Top             =   2750
            Width           =   2200
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   1965
            Picture         =   "FrmLivRelCiapModB.frx":80EA
            Style           =   1  'Graphical
            TabIndex        =   37
            ToolTipText     =   "Filtrar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   1635
            Picture         =   "FrmLivRelCiapModB.frx":89B4
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   51
            Left            =   1305
            Picture         =   "FrmLivRelCiapModB.frx":927E
            Style           =   1  'Graphical
            TabIndex        =   35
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
            Index           =   6
            Left            =   2304
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   39
            Top             =   2750
            Width           =   4430
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   61
            Left            =   5750
            Picture         =   "FrmLivRelCiapModB.frx":9B48
            Style           =   1  'Graphical
            TabIndex        =   40
            ToolTipText     =   "Classificar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   62
            Left            =   6075
            Picture         =   "FrmLivRelCiapModB.frx":A412
            Style           =   1  'Graphical
            TabIndex        =   41
            Top             =   2398
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   63
            Left            =   6400
            Picture         =   "FrmLivRelCiapModB.frx":ACDC
            Style           =   1  'Graphical
            TabIndex        =   42
            ToolTipText     =   "Filtrar"
            Top             =   2398
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1740
            Index           =   7
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   44
            Top             =   4060
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   71
            Left            =   5750
            Picture         =   "FrmLivRelCiapModB.frx":B5A6
            Style           =   1  'Graphical
            TabIndex        =   45
            ToolTipText     =   "Classificar"
            Top             =   3718
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   72
            Left            =   6075
            Picture         =   "FrmLivRelCiapModB.frx":BE70
            Style           =   1  'Graphical
            TabIndex        =   46
            Top             =   3718
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   73
            Left            =   6400
            Picture         =   "FrmLivRelCiapModB.frx":C73A
            Style           =   1  'Graphical
            TabIndex        =   48
            Top             =   3718
            Width           =   320
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(3)"
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   3
            Left            =   60
            TabIndex        =   23
            Top             =   1305
            Width           =   2300
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(4)"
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
            Index           =   4
            Left            =   3400
            TabIndex        =   28
            Top             =   1305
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
            Height          =   312
            Index           =   2
            Left            =   3400
            TabIndex        =   18
            Top             =   190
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
            TabIndex        =   13
            Top             =   190
            Width           =   2300
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(5)"
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   5
            Left            =   60
            TabIndex        =   33
            Top             =   2410
            Width           =   1200
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(6)"
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   6
            Left            =   2304
            TabIndex        =   38
            Top             =   2410
            Width           =   3390
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(7)"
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
            Index           =   7
            Left            =   60
            TabIndex        =   43
            Top             =   3730
            Width           =   5700
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmLivRelCiapModB.frx":D004
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivRelCiapModB.frx":D8CE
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
            TabIndex        =   47
            Top             =   5840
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
         Picture         =   "FrmLivRelCiapModB.frx":E198
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "FrmLivRelCiapModB"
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
    TxtDataMin.Text = Format(PSqlMinTab("CafBens", "DataBase"), "DD/MM/YYYY")
    TxtDataMax.Text = Format(PSqlMaxTab("CafBens", "DataBase"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtRegMin.Text = PSqlMinTab("CafBens", "Registro")
    TxtRegMax.Text = PSqlMaxTab("CafBens", "Registro")
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    '******************************PADRONIZACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":                  LstTam(LstMax) = 2       '1
    LstMax = LstMax + 1: LstNom(LstMax) = "Classe":                   LstTam(LstMax) = 2       '2
    LstMax = LstMax + 1: LstNom(LstMax) = "Local":                    LstTam(LstMax) = 4       '3
    LstMax = LstMax + 1: LstNom(LstMax) = "Grupo":                    LstTam(LstMax) = 7       '4
    LstMax = LstMax + 1: LstNom(LstMax) = "CCusto":                   LstTam(LstMax) = 5       '5
    LstMax = LstMax + 1: LstNom(LstMax) = "Fornecedor":               LstTam(LstMax) = 7       '6
    LstMax = LstMax + 1: LstNom(LstMax) = "Registro":                 LstTam(LstMax) = 10      '7
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + (LstNom(A)))
    Next A
    '****************************************************************************************************************************
'    LblLista(5).Caption = " TIPO MOVIMENTO"
'    LblLista(7).Caption = " CONTA FINANCEIRA"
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
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin.Text)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    TxtDataMin.BackColor = &H80000005
    If Len(TxtDataMin.Text) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin.Text: Mascara: TxtDataMin.Text = MascRet
        LimpaLista (0)
    End If
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax.Text)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    TxtDataMax.BackColor = &H80000005
    If Len(TxtDataMax.Text) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax.Text: Mascara: TxtDataMax.Text = MascRet
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtRegMin_GotFocus()
    TxtRegMin.SelStart = 0
    TxtRegMin.SelLength = Len(TxtRegMin.Text)
    TxtRegMin.BackColor = &H80000016
End Sub
Private Sub TxtRegMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegMin_LostFocus()
    TxtRegMin.BackColor = &H80000005
    If TxtRegMin <> "" Then
        MascTip = "#######-##": MascCpo = TxtRegMin.Text: Mascara: TxtRegMin.Text = MascRet
        LimpaLista (0)
    End If
End Sub
Private Sub TxtRegMax_GotFocus()
    TxtRegMax.SelStart = 0
    TxtRegMax.SelLength = Len(TxtRegMax.Text)
    TxtRegMax.BackColor = &H80000016
End Sub
Private Sub TxtRegMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegMax_LostFocus()
    TxtRegMax.BackColor = &H80000005
    If TxtRegMax <> "" Then
        MascTip = "#######-##": MascCpo = TxtRegMax.Text: Mascara: TxtRegMax.Text = MascRet
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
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
        CmdLista(A * 10 + 2).Enabled = False: CmdLista(A * 10 + 2).Picture = ImgLista(0).Picture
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
    LimpaLista (Index)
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
        SQL = SQL + " M.Empresa AS Codigo," + Chr(13)
        SQL = SQL + " V.Fantasia AS Nome" + Chr(13)
        SQL = SQL + " FROM  CafBens M,LivCiapCaf L,CadEmpresa V" + Chr(13)
        SQL = SQL + " WHERE M.DataBase BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Empresa = L.Empresa" + Chr(13)
        SQL = SQL + " AND   M.Registro = L.Registro" + Chr(13)
        SQL = SQL + " AND   M.Empresa = V.Codigo" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " M.Empresa," + Chr(13)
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
            MsgBox "Não há código para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CafBens M,LivCiapCaf L,CafClasse V" + Chr(13)
        SQL = SQL + " WHERE M.DataBase BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Empresa = L.Empresa" + Chr(13)
        SQL = SQL + " AND   M.Classe = V.Codigo" + Chr(13)
        SQL = SQL + " AND   M.Registro = L.Registro" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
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
            MsgBox "Não há código para este filtro...", vbInformation, "Atenção !!!"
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
        SQL = SQL + " FROM  CafBens M,LivCiapCaf L,CafLocal V" + Chr(13)
        SQL = SQL + " WHERE M.DataBase BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Empresa = L.Empresa" + Chr(13)
        SQL = SQL + " AND   M.Registro = L.Registro" + Chr(13)
        SQL = SQL + " AND   M.Local = V.Codigo" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.Classe") + Chr(13)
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
            MsgBox "Não há código para este filtro...", vbInformation, "Atenção !!!"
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
        SQL = SQL + " FROM  CafBens M,LivCiapCaf L,CafGrupo V" + Chr(13)
        SQL = SQL + " WHERE M.DataBase BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Empresa = L.Empresa" + Chr(13)
        SQL = SQL + " AND   M.Registro = L.Registro" + Chr(13)
        SQL = SQL + " AND   M.Grupo = V.Codigo" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.Classe") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Local") + Chr(13)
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
            MsgBox "Não há código para este filtro...", vbInformation, "Atenção !!!"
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
        SQL = SQL + " FROM  CafBens M,LivCiapCaf L,CadCCusto V" + Chr(13)
        SQL = SQL + " WHERE M.DataBase BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Empresa = L.Empresa" + Chr(13)
        SQL = SQL + " AND   M.Registro = L.Registro" + Chr(13)
        SQL = SQL + " AND   M.CCusto = V.Codigo" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.Classe") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Local") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.Grupo") + Chr(13)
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
            MsgBox "Não há código para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 6 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " NVL(V.Codigo,'00000-0') AS Codigo," + Chr(13)
        SQL = SQL + " NVL(V.Nome,'NÃO CADASTRADO') AS Nome," + Chr(13)
        SQL = SQL + " M.FornecedorNome AS FornecedorNome" + Chr(13)
        SQL = SQL + " FROM  CafBens M,LivCiapCaf L,CadFornecedor V" + Chr(13)
        SQL = SQL + " WHERE M.DataBase BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Empresa = L.Empresa" + Chr(13)
        SQL = SQL + " AND   M.Registro = L.Registro" + Chr(13)
        SQL = SQL + " AND   M.Fornecedor = V.Codigo (+)" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.Classe") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Local") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.Grupo") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "M.CCusto") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " NVL(V.Codigo,'00000-0')," + Chr(13)
        SQL = SQL + " NVL(V.Nome,'NÃO CADASTRADO')," + Chr(13)
        SQL = SQL + " M.FornecedorNome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If MNull(TblCons("Nome")) = MNull(TblCons("FornecedorNome")) Or MNull(TblCons("FornecedorNome")) = "" Then
                   Nome = MNull(TblCons("Nome"))
                Else
                   Nome = MNull(TblCons("Nome")) + "/" + MNull(TblCons("FornecedorNome"))
                End If
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + Nome + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Nome + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há código para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 7 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " M.Registro AS Codigo," + Chr(13)
        SQL = SQL + " M.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  CafBens M,LivCiapCaf L" + Chr(13)
        SQL = SQL + " WHERE M.DataBase BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   M.Empresa = L.Empresa" + Chr(13)
        SQL = SQL + " AND   M.Registro = L.Registro" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.Classe") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Local") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.Grupo") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "M.CCusto") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "M.Fornecedor") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " M.Registro," + Chr(13)
        SQL = SQL + " M.Descricao"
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
            MsgBox "Não há código para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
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
    Screen.MousePointer = vbHourglass
   '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 20
    Termometro.Visible = True
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 2
    '************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " DataBase      DATE        ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 4
    '************************************************************************************************************************
    For A = 1 To LstMax
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
        SQL = SQL + " (Empresa,DataBase,Filtro)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Left(PLstSel("T", Lista(A), LstTam(A), "R", True), 2048)) + ")"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
    Next A
    Termometro.Value = 6
    '****************************************************************************************************************************
    Me.Caption = "Gerando Tabela Auxiliar - CafBensRel..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_CafBensRel"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 8
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_CafBensRel AS " + Chr(13)
    SQL = SQL + " SELECT M.*" + Chr(13)
    SQL = SQL + " FROM  CafBens M,LivCiapCaf L" + Chr(13)
    SQL = SQL + " WHERE M.DataBase BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
    SQL = SQL + " AND   M.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + " AND   M.Registro = L.Registro" + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.Classe") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Local") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.Grupo") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "M.CCusto") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "M.Fornecedor") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(7), LstTam(7), "R", True, "M.Registro")
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 10
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Tabela Auxiliar - LivCiapCafRel..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivCiapCafRel"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 12
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivCiapCafRel AS " + Chr(13)
    SQL = SQL + " SELECT L.*" + Chr(13)
    SQL = SQL + " FROM  CafBens M,LivCiapCaf L" + Chr(13)
    SQL = SQL + " WHERE M.DataBase BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    SQL = SQL + " AND   M.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
    SQL = SQL + " AND   M.Empresa = L.Empresa" + Chr(13)
    SQL = SQL + " AND   M.Registro = L.Registro" + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "M.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "M.Classe") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "M.Local") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "M.Grupo") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "M.CCusto") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(6), LstTam(6), "R", True, "M.Fornecedor") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(7), LstTam(7), "R", True, "M.Registro")
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 15
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Movimentações  - LivCiapCafItemRel..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivCiapCafItemRel"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 12
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivCiapCafItemRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Registro      VARCHAR2(10) ," + Chr(13)
    SQL = SQL + " Linha         VARCHAR2(3) ," + Chr(13)
    SQL = SQL + " Detalhe       VARCHAR2(135)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 17
    '****************************************************************************************************************************
    Dim Detalhe(6, 14) As String
    '****************************************************************************************************************************
    Detalhe(1, 1) = MCenterSt("1º ANO", 38)
    Detalhe(2, 1) = MCenterSt("2º ANO", 38)
    Detalhe(3, 1) = MCenterSt("3º ANO", 38)
    Detalhe(4, 1) = MCenterSt("4º ANO", 38)
    Detalhe(5, 1) = MCenterSt("5º ANO", 38)
    Detalhe(6, 1) = MCenterSt("5-ESTORNO POR SAÍDA OU PERDA", 38)
    '****************************************************************************************************************************
    Detalhe(1, 2) = "  Mês           Fator        Valor    "
    Detalhe(2, 2) = "  Mês           Fator        Valor    "
    Detalhe(3, 2) = "  Mês           Fator        Valor    "
    Detalhe(4, 2) = "  Mês           Fator        Valor    "
    Detalhe(5, 2) = "  Mês           Fator        Valor    "
    Detalhe(6, 2) = "  Mês           Fator        Valor    "
    '****************************************************************************************************************************
    SQL = "SELECT * " + Chr(13)
    SQL = SQL + " FROM  LivCiapCafItem" + Chr(13)
    SQL = SQL + " WHERE (Empresa,Registro) IN (SELECT Empresa,Registro" + Chr(13)
    SQL = SQL + "                              FROM " + "T" + UsuarioCodigo + "_CafBensRel" + Chr(13)
    SQL = SQL + "                             )" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " SUBSTR(MesAno,3,2)," + Chr(13)
    SQL = SQL + " SUBSTR(MesAno,1,2)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       Ac = ""
       Mes = 0
       While Not (TblCons.EOF)
            If Ac <> TblCons("Empresa") + TblCons("Registro") Then
               If Ac <> "" Then GoSub GerarDetalhe
               Ac = TblCons("Empresa") + TblCons("Registro")
               Mes = 0
               MesBase = TblCons("MesAno")
            End If
            Mes = Mes + 1
            X = Int((Mes - 1) / 12) + 1
            Y = Mes Mod 12 + 2: If Y = 2 Then Y = 14
            Detalhe(X, Y) = "  " + TblCons("MesAno") + PFormat(TblCons("Fator"), "999999999#,####") + PFormat(TblCons("ValorCreditadoOk"), "99.999.99#,##") + "    "
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    GoSub GerarDetalhe
    Termometro.Value = 20
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + "LivRelCiapModB.Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Exit Sub
GerarDetalhe:
    If Mes = 0 Then Return
    For ALoop = Mes + 1 To 60
        MesBase = MDataPrx(MesBase)
        X = Int((ALoop - 1) / 12) + 1
        Y = ALoop Mod 12 + 2: If Y = 2 Then Y = 14
        Detalhe(X, Y) = "  " + MesBase + "         0,0000         0,00    "
        Detalhe(X, Y) = "  " + MesBase + "            -            -      "
    Next ALoop
    '****************************************************************************************************************************
    Linha = 0
    '****************************************************************************************************************************
    For ALoop = 1 To 14
        '****************************************************************************************************************************
        Linha = Linha + 1
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivCiapCafItemRel" + Chr(13)
        SQL = SQL + " ("
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Linha," + Chr(13)
        SQL = SQL + " Detalhe" + Chr(13)
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(Left(Ac, 2)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Right(Ac, 10)) + "," + Chr(13)
        SQL = SQL + MSqlStr(PFormat(Linha, "###")) + "," + Chr(13)
        SQL = SQL + MSqlStr("   " + Detalhe(1, ALoop) + "      " + Detalhe(2, ALoop) + "      " + Detalhe(3, ALoop)) + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
    Next ALoop
    '****************************************************************************************************************************
    For ALoop = 1 To 3
        '****************************************************************************************************************************
        Linha = Linha + 1
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivCiapCafItemRel" + Chr(13)
        SQL = SQL + " ("
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Linha," + Chr(13)
        SQL = SQL + " Detalhe" + Chr(13)
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(Left(Ac, 2)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Right(Ac, 10)) + "," + Chr(13)
        SQL = SQL + MSqlStr(PFormat(Linha, "###")) + "," + Chr(13)
        SQL = SQL + MSqlStr("") + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
    Next ALoop
    '****************************************************************************************************************************
    For ALoop = 1 To 14
        '****************************************************************************************************************************
        Linha = Linha + 1
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivCiapCafItemRel" + Chr(13)
        SQL = SQL + " ("
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Linha," + Chr(13)
        SQL = SQL + " Detalhe" + Chr(13)
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(Left(Ac, 2)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Right(Ac, 10)) + "," + Chr(13)
        SQL = SQL + MSqlStr(PFormat(Linha, "###")) + "," + Chr(13)
        SQL = SQL + MSqlStr("   " + Detalhe(4, ALoop) + "      " + Detalhe(5, ALoop) + "      " + Detalhe(6, ALoop)) + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
    Next ALoop
    '****************************************************************************************************************************
    Return
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

