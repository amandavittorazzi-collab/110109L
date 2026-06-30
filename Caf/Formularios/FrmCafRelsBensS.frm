VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCafRelsBensS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios de Cadastro de Bens-Patrimônio"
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
   Icon            =   "FrmCafRelsBensS.frx":0000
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
         Left            =   120
         Picture         =   "FrmCafRelsBensS.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   90
         Picture         =   "FrmCafRelsBensS.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2760
         Picture         =   "FrmCafRelsBensS.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   5870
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
         Height          =   3210
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   5662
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
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2700
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4590
         TabIndex        =   3
         Top             =   180
         Width           =   6825
         _Version        =   65536
         _ExtentX        =   12039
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
         Begin VB.ListBox ListaGrupo 
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   49
            Top             =   4850
            Width           =   3000
         End
         Begin VB.ListBox ListaGrupoSelecionado 
            Height          =   900
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   48
            Top             =   4850
            Width           =   3000
         End
         Begin VB.PictureBox CmdGrupoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":0EA8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   47
            ToolTipText     =   "Filtrar"
            Top             =   5430
            Width           =   300
         End
         Begin VB.PictureBox CmdGrupoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":1072
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   46
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   5130
            Width           =   300
         End
         Begin VB.PictureBox CmdGrupoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":123C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   45
            ToolTipText     =   "Selecionar Todos"
            Top             =   4830
            Width           =   300
         End
         Begin VB.ListBox ListaLocal 
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   42
            Top             =   3740
            Width           =   3000
         End
         Begin VB.ListBox ListaLocalSelecionado 
            Height          =   900
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   41
            Top             =   3740
            Width           =   3000
         End
         Begin VB.PictureBox CmdLocalOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":1406
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   40
            ToolTipText     =   "Filtrar"
            Top             =   4380
            Width           =   300
         End
         Begin VB.PictureBox CmdLocalNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":15D0
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   39
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   4080
            Width           =   300
         End
         Begin VB.PictureBox CmdLocalTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":179A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   38
            ToolTipText     =   "Selecionar Todos"
            Top             =   3780
            Width           =   300
         End
         Begin VB.ListBox ListaCCusto 
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   35
            Top             =   2605
            Width           =   3000
         End
         Begin VB.ListBox ListaCCustoSelecionado 
            Height          =   900
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   34
            Top             =   2605
            Width           =   3000
         End
         Begin VB.PictureBox CmdCCustoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":1964
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   33
            ToolTipText     =   "Filtrar"
            Top             =   3270
            Width           =   300
         End
         Begin VB.PictureBox CmdCCustoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":1B2E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   32
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   2970
            Width           =   300
         End
         Begin VB.PictureBox CmdCCustoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":1CF8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   31
            ToolTipText     =   "Selecionar Todos"
            Top             =   2670
            Width           =   300
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            Height          =   900
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   10
            Top             =   350
            Width           =   3000
         End
         Begin VB.ListBox ListaEmpresa 
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   5
            Top             =   350
            Width           =   3000
         End
         Begin VB.PictureBox CmdEmpresaOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":1EC2
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   8
            ToolTipText     =   "Filtrar"
            Top             =   960
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":208C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   7
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   660
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":2256
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   6
            ToolTipText     =   "Selecionar Todos"
            Top             =   360
            Width           =   300
         End
         Begin VB.PictureBox CmdClasseTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":2420
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   13
            ToolTipText     =   "Selecionar Todos"
            Top             =   1530
            Width           =   300
         End
         Begin VB.PictureBox CmdClasseNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":25EA
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   14
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   1830
            Width           =   300
         End
         Begin VB.PictureBox CmdClasseOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCafRelsBensS.frx":27B4
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   15
            ToolTipText     =   "Filtrar"
            Top             =   2130
            Width           =   300
         End
         Begin VB.ListBox ListaClasseSelecionado 
            Height          =   900
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   1480
            Width           =   3000
         End
         Begin VB.ListBox ListaClasse 
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   1480
            Width           =   3000
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "GRUPO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   51
            Top             =   4650
            Width           =   3000
         End
         Begin VB.Label Label6 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3680
            TabIndex        =   50
            Top             =   4650
            Width           =   3000
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "LOCAL"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   44
            Top             =   3525
            Width           =   3000
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3680
            TabIndex        =   43
            Top             =   3525
            Width           =   3000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "C.CUSTO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   37
            Top             =   2400
            Width           =   3000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3680
            TabIndex        =   36
            Top             =   2400
            Width           =   3000
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3680
            TabIndex        =   9
            Top             =   120
            Width           =   3000
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESA"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   4
            Top             =   120
            Width           =   3000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3680
            TabIndex        =   16
            Top             =   1280
            Width           =   3000
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "CLASSE"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   11
            Top             =   1280
            Width           =   3000
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00E3FDFB&
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   100
            TabIndex        =   18
            Top             =   5760
            Width           =   6615
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   1095
         Left            =   105
         TabIndex        =   21
         Top             =   4020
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
         Begin VB.TextBox TxtBaiIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   57
            Top             =   750
            Width           =   1400
         End
         Begin VB.TextBox TxtBaiFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   56
            Top             =   750
            Width           =   1400
         End
         Begin VB.TextBox TxtAquIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   53
            Top             =   450
            Width           =   1400
         End
         Begin VB.TextBox TxtAquFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   52
            Top             =   450
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   23
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   22
            Top             =   150
            Width           =   1400
         End
         Begin VB.Label LblBaixa 
            AutoSize        =   -1  'True
            Caption         =   "Baixa :"
            Height          =   210
            Left            =   105
            TabIndex        =   59
            Top             =   750
            Width           =   495
         End
         Begin VB.Label LblBaixaA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   58
            Top             =   750
            Width           =   120
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Aquisição :"
            Height          =   210
            Left            =   105
            TabIndex        =   55
            Top             =   450
            Width           =   810
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   54
            Top             =   450
            Width           =   120
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   25
            Top             =   150
            Width           =   120
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Data Base :"
            Height          =   210
            Left            =   105
            TabIndex        =   24
            Top             =   150
            Width           =   840
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   465
         Left            =   90
         TabIndex        =   26
         Top             =   3450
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
            Left            =   120
            TabIndex        =   27
            Top             =   180
            Width           =   1400
            _Version        =   65536
            _ExtentX        =   2469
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
         Begin Threed.SSOption OptBaixado 
            Height          =   225
            Left            =   1620
            TabIndex        =   28
            Top             =   180
            Width           =   1395
            _Version        =   65536
            _ExtentX        =   2469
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
         Begin Threed.SSOption OptGeral 
            Height          =   225
            Left            =   3390
            TabIndex        =   29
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
   End
End
Attribute VB_Name = "FrmCafRelsBensS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'****************************************************************************************************************************
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
Dim Titulo As String
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    Me.Show
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    If EmpresaFixa <> 0 Then
        ListaEmpresa.Enabled = False
        ListaEmpresaSelecionado.Enabled = False
        CmdEmpresaTodos.Enabled = False
        CmdEmpresaNenhum.Enabled = False
    End If
   '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    SQL = " SELECT MIN(DataBase) AS DataBase " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CafBens " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEmiIni = Format(TblCons("DataBase"), "DD/MM/YYYY")
    Set TblCons = Nothing
    TxtEmiFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    SQL = " SELECT MIN(Aquisicao) AS Aquisicao " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CafBens " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtAquIni = Format(TblCons("Aquisicao"), "DD/MM/YYYY")
    Set TblCons = Nothing
    TxtAquFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtBaiMin = "01/01/" + Right(Format(TblWorkEmp("Data"), "DD/MM/YYYY"), 4)
    TxtBaiMax = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    CalcMesAno
    '****************************************************************************************************************************
    LimpaLista ("Geral")
    LblBaixa.Visible = False
    LblBaixaA.Visible = False
    TxtBaiMin.Visible = False
    TxtBaiMax.Visible = False
    TxtEmiIni.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + DbaRel + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + DbaRel + ".Txt"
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
'*********************************************************************************************************************************
'************************************************** Filtrar **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If ListaRelatorio.ListIndex < 0 Then
       MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
       ListaRelatorio.SetFocus
       Exit Sub
    End If
   '****************************************************************************************************************************
    CarregaEmpresa
   '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub

'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Fantasia " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Empresa FROM CafBens " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    If FlagPatrimonioRel = True Then
          SQL = SQL + "            Codigo >" + MSqlStr("50") + Chr(13)
    Else
          SQL = SQL + "            Codigo <=" + MSqlStr("50") + Chr(13)
    End If
    If OptAberto.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NULL)" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NOT NULL)" + Chr(13)
    End If
    If OptGeral.Value = True Then
       SQL = SQL + ")" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Codigo,Fantasia"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + " " + Left(TblCons("Fantasia") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresa.RemoveItem (ListaEmpresa.ListIndex)
    ListaEmpresaSelecionado.AddItem (Lista)
    ListaEmpresa.SetFocus
    '****************************************************************************************************************************
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    ListaEmpresaSelecionado.RemoveItem (ListaEmpresaSelecionado.ListIndex)
    ListaEmpresaSelecionado.SetFocus
    '****************************************************************************************************************************
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresa_Click()
    LblDisp = ListaEmpresa
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresaSelecionado_Click()
    LblDisp = ListaEmpresaSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpresaTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpresaNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpresaOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Empresa ...", vbInformation, "Atenção ! ! !"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroEmpresaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroEmpresaTmp" + Chr(13)
    SQL = SQL + " (Empresa   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '****************************************************************************************************************************
    Call SqlLdrCtl(UsuarioOracle, "FiltroEmpresaTmp", "" + PastaLinner + "Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaEmpresaSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("" + PastaLinner + "Control.Txt")
    '********************************************************************************************************************
    '******************************************************************************************************************
    SQL = " CREATE INDEX IX_Empresa ON " + UsuarioOracle + ".FiltroEmpresaTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaClasse
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Classe ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaClasse()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista ("Classe")
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CafClasse" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Classe FROM CafBens " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NULL)" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NOT NULL)" + Chr(13)
    End If
    If OptGeral.Value = True Then
       SQL = SQL + ")" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaClasse.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaClasse_DblClick()
    Lista = ListaClasse
    If Lista = "" Then Exit Sub
    ListaClasse.RemoveItem (ListaClasse.ListIndex)
    ListaClasseSelecionado.AddItem (Lista)
    ListaClasse.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaClasseSelecionado_DblClick()
    Lista = ListaClasseSelecionado
    If Lista = "" Then Exit Sub
    ListaClasse.AddItem (Lista)
    ListaClasseSelecionado.RemoveItem (ListaClasseSelecionado.ListIndex)
    ListaClasseSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaClasse_Click()
    LblDisp = ListaClasse
    '****************************************************************************************************************************
    LimpaLista ("Classe")
    '****************************************************************************************************************************
End Sub
Private Sub ListaClasseSelecionado_Click()
    LblDisp = ListaClasseSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Classe")
    '****************************************************************************************************************************
End Sub
Private Sub CmdClasseTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaClasse.ListCount - 1
        ListaClasseSelecionado.AddItem (ListaClasse.List(A))
    Next A
    ListaClasse.Clear
    ListaClasseSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Classe")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdClasseNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaClasseSelecionado.ListCount - 1
        ListaClasse.AddItem (ListaClasseSelecionado.List(A))
    Next A
    ListaClasseSelecionado.Clear
    ListaClasse.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Classe")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdClasseOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaClasseSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Classe ...", vbInformation, "Atenção ! ! !"
        ListaClasse.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroClasseTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroClasseTmp" + Chr(13)
    SQL = SQL + " (Classe   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroClasseTmp", "" + PastaLinner + "Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaClasseSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaClasseSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("" + PastaLinner + "Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classe ON " + UsuarioOracle + ".FiltroClasseTmp (Classe) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaCCusto
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** CCusto ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaCCusto()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista ("CCusto")
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadCCusto" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT CCusto FROM CafBens " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Classe IN (SELECT Classe FROM " + UsuarioOracle + ".FiltroClasseTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NULL)" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NOT NULL)" + Chr(13)
    End If
    If OptGeral.Value = True Then
       SQL = SQL + ")" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaCCusto.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaCCusto_DblClick()
    Lista = ListaCCusto
    If Lista = "" Then Exit Sub
    ListaCCusto.RemoveItem (ListaCCusto.ListIndex)
    ListaCCustoSelecionado.AddItem (Lista)
    ListaCCusto.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("CCusto")
    '****************************************************************************************************************************
End Sub
Private Sub ListaCCustoSelecionado_DblClick()
    Lista = ListaCCustoSelecionado
    If Lista = "" Then Exit Sub
    ListaCCusto.AddItem (Lista)
    ListaCCustoSelecionado.RemoveItem (ListaCCustoSelecionado.ListIndex)
    ListaCCustoSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("CCusto")
    '****************************************************************************************************************************
End Sub
Private Sub ListaCCusto_Click()
    LblDisp = ListaCCusto
    '****************************************************************************************************************************
    LimpaLista ("CCusto")
    '****************************************************************************************************************************
End Sub
Private Sub ListaCCustoSelecionado_Click()
    LblDisp = ListaCCustoSelecionado
    '****************************************************************************************************************************
    LimpaLista ("CCusto")
    '****************************************************************************************************************************
End Sub
Private Sub CmdCCustoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaCCusto.ListCount - 1
        ListaCCustoSelecionado.AddItem (ListaCCusto.List(A))
    Next A
    ListaCCusto.Clear
    ListaCCustoSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("CCusto")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdCCustoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaCCustoSelecionado.ListCount - 1
        ListaCCusto.AddItem (ListaCCustoSelecionado.List(A))
    Next A
    ListaCCustoSelecionado.Clear
    ListaCCusto.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("CCusto")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdCCustoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaCCustoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma CCusto ...", vbInformation, "Atenção ! ! !"
        ListaCCusto.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroCCustoTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroCCustoTmp" + Chr(13)
    SQL = SQL + " (CCusto   VARCHAR2(5))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroCCustoTmp", "" + PastaLinner + "Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaCCustoSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaCCustoSelecionado.List(A), 5)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("" + PastaLinner + "Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX CCusto ON " + UsuarioOracle + ".FiltroCCustoTmp (CCusto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaLocal
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Local ************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaLocal()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CafLocal" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Local FROM CafBens " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Classe IN (SELECT Classe FROM " + UsuarioOracle + ".FiltroClasseTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            CCusto IN (SELECT CCusto FROM " + UsuarioOracle + ".FiltroCCustoTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NULL)" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NOT NULL)" + Chr(13)
    End If
    If OptGeral.Value = True Then
       SQL = SQL + ")" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaLocal.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaLocal_DblClick()
    Lista = ListaLocal
    If Lista = "" Then Exit Sub
    ListaLocal.RemoveItem (ListaLocal.ListIndex)
    ListaLocalSelecionado.AddItem (Lista)
    ListaLocal.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
End Sub
Private Sub ListaLocalSelecionado_DblClick()
    Lista = ListaLocalSelecionado
    If Lista = "" Then Exit Sub
    ListaLocal.AddItem (Lista)
    ListaLocalSelecionado.RemoveItem (ListaLocalSelecionado.ListIndex)
    ListaLocalSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
End Sub
Private Sub ListaLocal_Click()
    LblDisp = ListaLocal
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
End Sub
Private Sub ListaLocalSelecionado_Click()
    LblDisp = ListaLocalSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
End Sub
Private Sub CmdLocalTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaLocal.ListCount - 1
        ListaLocalSelecionado.AddItem (ListaLocal.List(A))
    Next A
    ListaLocal.Clear
    ListaLocalSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdLocalNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaLocalSelecionado.ListCount - 1
        ListaLocal.AddItem (ListaLocalSelecionado.List(A))
    Next A
    ListaLocalSelecionado.Clear
    ListaLocal.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdLocalOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaLocalSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Local ...", vbInformation, "Atenção ! ! !"
        ListaLocal.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroLocalTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroLocalTmp" + Chr(13)
    SQL = SQL + " (Local   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroLocalTmp", "" + PastaLinner + "Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaLocalSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaLocalSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("" + PastaLinner + "Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Local ON " + UsuarioOracle + ".FiltroLocalTmp (Local) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaGrupo
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Grupo ************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaGrupo()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista ("Grupo")
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CafGrupo" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Grupo FROM CafBens " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Classe IN (SELECT Classe FROM " + UsuarioOracle + ".FiltroClasseTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            CCusto IN (SELECT CCusto FROM " + UsuarioOracle + ".FiltroCCustoTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Local IN (SELECT Local FROM " + UsuarioOracle + ".FiltroLocalTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NULL)" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NOT NULL)" + Chr(13)
    End If
    If OptGeral.Value = True Then
       SQL = SQL + ")" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaGrupo.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaGrupo_DblClick()
    Lista = ListaGrupo
    If Lista = "" Then Exit Sub
    ListaGrupo.RemoveItem (ListaGrupo.ListIndex)
    ListaGrupoSelecionado.AddItem (Lista)
    ListaGrupo.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Grupo")
    '****************************************************************************************************************************
End Sub
Private Sub ListaGrupoSelecionado_DblClick()
    Lista = ListaGrupoSelecionado
    If Lista = "" Then Exit Sub
    ListaGrupo.AddItem (Lista)
    ListaGrupoSelecionado.RemoveItem (ListaGrupoSelecionado.ListIndex)
    ListaGrupoSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Grupo")
    '****************************************************************************************************************************
End Sub
Private Sub ListaGrupo_Click()
    LblDisp = ListaGrupo
    '****************************************************************************************************************************
    LimpaLista ("Grupo")
    '****************************************************************************************************************************
End Sub
Private Sub ListaGrupoSelecionado_Click()
    LblDisp = ListaGrupoSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Grupo")
    '****************************************************************************************************************************
End Sub
Private Sub CmdGrupoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaGrupo.ListCount - 1
        ListaGrupoSelecionado.AddItem (ListaGrupo.List(A))
    Next A
    ListaGrupo.Clear
    ListaGrupoSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Grupo")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdGrupoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaGrupoSelecionado.ListCount - 1
        ListaGrupo.AddItem (ListaGrupoSelecionado.List(A))
    Next A
    ListaGrupoSelecionado.Clear
    ListaGrupo.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Grupo")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdGrupoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaGrupoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Grupo ...", vbInformation, "Atenção ! ! !"
        ListaGrupo.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroGrupoTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroGrupoTmp" + Chr(13)
    SQL = SQL + " (Grupo   VARCHAR2(7))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroGrupoTmp", "" + PastaLinner + "Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaGrupoSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaGrupoSelecionado.List(A), 7)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("" + PastaLinner + "Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Grupo ON " + UsuarioOracle + ".FiltroGrupoTmp (Grupo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaRelatorio
    CmdImpOK.Enabled = True
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Relatorio ********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaRelatorio()
    '****************************************************************************************************************************
    Titulo = Me.Caption
    Me.Caption = "Limpando a Tabela ..."
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CafBensRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CafBensCalcRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128),"
    SQL = SQL + " AQUISICAO  VARCHAR2(128),"
    SQL = SQL + " BAIXA      VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To 99
        '************************************************************************************************************************
        SQL = "INSERT INTO " + UsuarioOracle + ".WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO,AQUISICAO,BAIXA)"
        SQL = SQL + " VALUES ("
        SQL = SQL + AspTip + Right("00" + CStr(A), 2) + AspTip + ","
        SQL = SQL + AspTip + " PERÍODO   : " + TxtEmiIni + " A " + TxtEmiFin + AspTip + ","
        SQL = SQL + AspTip + " AQUISIÇÃO : " + TxtAquIni + " A " + TxtAquIni + AspTip + ","
        SQL = SQL + AspTip + " BAIXA     : " + TxtBaiMin + " A " + TxtBaiMax + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '****************************************************************************************************************************
    Me.Caption = "Carregando Registros ..."
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CafBensRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM " + Chr(13)
    SQL = SQL + " CafBens " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Classe IN (SELECT Classe FROM " + UsuarioOracle + ".FiltroClasseTmp" + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CCusto IN (SELECT CCusto FROM " + UsuarioOracle + ".FiltroCCustoTmp" + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Local IN (SELECT Local FROM " + UsuarioOracle + ".FiltroLocalTmp" + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Grupo IN (SELECT Grupo FROM " + UsuarioOracle + ".FiltroGrupoTmp" + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Aquisicao BETWEEN " + MSqlDat(TxtAquIni) + " AND " + MSqlDat(TxtAquFin) + Chr(13)
    If OptBaixado.Value = True Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " DataBaixa BETWEEN " + MSqlDat(TxtBaiMin) + " AND " + MSqlDat(TxtBaiMax)
    End If
    If OptAberto.Value = True Then
       SQL = SQL + " AND " + Chr(13)
       SQL = SQL + " DataBaixa IS NULL" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + " AND " + Chr(13)
       SQL = SQL + " DataBaixa IS NOT NULL" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + UsuarioOracle + ".CafBensRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CafBensCalcRel" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM CafBensCalc " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM CafBensRel)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " MesAno IN (" + MesAnoBase + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*******************************************************'
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '*************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
Private Sub OptAberto_Click(Value As Integer)
    LimpaLista ("Geral")
    LblBaixa.Visible = False
    LblBaixaA.Visible = False
    TxtBaiMin.Visible = False
    TxtBaiMax.Visible = False
End Sub
Private Sub OptBaixado_Click(Value As Integer)
    LimpaLista ("Geral")
    LblBaixa.Visible = True
    LblBaixaA.Visible = True
    TxtBaiMin.Visible = True
    TxtBaiMax.Visible = True
End Sub
Private Sub OptGeral_Click(Value As Integer)
    LimpaLista ("Geral")
    LblBaixa.Visible = False
    LblBaixaA.Visible = False
    TxtBaiMin.Visible = False
    TxtBaiMax.Visible = False
End Sub
Function LimpaLista(ByVal Lista As String)
    If UCase(Lista) = UCase("Grupo") Then Exit Function
    ListaGrupo.Clear
    ListaGrupoSelecionado.Clear
    If UCase(Lista) = UCase("Local") Then Exit Function
    ListaLocal.Clear
    ListaLocalSelecionado.Clear
    If UCase(Lista) = UCase("CCusto") Then Exit Function
    ListaCCusto.Clear
    ListaCCustoSelecionado.Clear
    If UCase(Lista) = UCase("Classe") Then Exit Function
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    If UCase(Lista) = UCase("Empresa") Then Exit Function
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
End Function
Private Sub TxtEmiIni_GotFocus()
    TxtEmiIni.SelStart = 0
    TxtEmiIni.SelLength = Len(TxtEmiIni)
End Sub
Private Sub TxtEmiIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 OR  KeyAscii = 8 OR KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiIni_LostFocus()
     TxtEmiIni = PFormat(TxtEmiIni, "##/##/####")
    CalcMesAno
End Sub
Private Sub TxtEmiFin_GotFocus()
    TxtEmiFin.SelStart = 0
    TxtEmiFin.SelLength = Len(TxtEmiFin)
End Sub
Private Sub TxtEmiFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 OR  KeyAscii = 8 OR KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiFin_LostFocus()
    TxtEmiFin = PFormat(TxtEmiFin, "##/##/####")
    CalcMesAno
End Sub
Private Sub TxtAquIni_GotFocus()
    TxtAquIni.SelStart = 0
    TxtAquIni.SelLength = Len(TxtAquIni)
End Sub
Private Sub TxtAquIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAquIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 OR  KeyAscii = 8 OR KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtAquIni_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtAquIni: Mascara: TxtAquIni = MascRet
End Sub
Private Sub TxtAquFin_GotFocus()
    TxtAquFin.SelStart = 0
    TxtAquFin.SelLength = Len(TxtAquFin)
End Sub
Private Sub TxtAquFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAquFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 OR  KeyAscii = 8 OR KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtAquFin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtAquFin: Mascara: TxtAquFin = MascRet
End Sub
Private Sub TxtBaiMin_GotFocus()
    TxtBaiMin.SelStart = 0
    TxtBaiMin.SelLength = Len(TxtBaiMin)
End Sub
Private Sub TxtBaiMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBaiMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 OR  KeyAscii = 8 OR KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBaiMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 OR  KeyAscii = 8 OR KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
Private Sub CalcMesAno()
    MesAnoBase = ""
    MES = Mid(TxtEmiIni, 4, 2)
    Ano = Mid(TxtEmiIni, 7, 4)
    QtdMes = 0
100
    MesAno = MFormat(MES, "##") + "/" + MFormat(Ano, "####")
    MesAnoBase = MesAnoBase + MSqlStr(MesAno)
    If MesAno <> Mid(TxtEmiFin, 4) Then
       MES = MES + 1
       If MES = 13 Then MES = 1: Ano = Ano + 1
       MesAnoBase = MesAnoBase + ","
       QtdMes = QtdMes + 1
       If QtdMes > 1000 Then Exit Sub
       GoTo 100
    End If
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    FlagPatrimonioRel = False
End Sub



