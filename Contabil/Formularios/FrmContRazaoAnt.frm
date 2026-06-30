VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContRazaoAnt 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Razões Contábeis"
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
   Icon            =   "FrmContRazaoAnt.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   150
      Top             =   6000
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
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      _Version        =   65536
      _ExtentX        =   20029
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
      Begin VB.CommandButton CmdOk 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   150
         Picture         =   "FrmContRazaoAnt.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   42
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5010
         Width           =   4305
      End
      Begin Crystal.CrystalReport ImprimirTxt 
         Left            =   630
         Top             =   5940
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
      Begin VB.CommandButton CmdNovoFiltro 
         Caption         =   "&Confirmar a Seleção"
         Height          =   600
         Index           =   0
         Left            =   4770
         Picture         =   "FrmContRazaoAnt.frx":0E54
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   5970
         Width           =   1995
      End
      Begin VB.CommandButton CmdNovoFiltro 
         Caption         =   "&Nova Seleção"
         Height          =   600
         Index           =   1
         Left            =   7080
         Picture         =   "FrmContRazaoAnt.frx":171E
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   5970
         Width           =   4200
      End
      Begin VB.Frame FraMul 
         Height          =   5350
         Left            =   11250
         TabIndex        =   29
         Top             =   1320
         Visible         =   0   'False
         Width           =   11280
         Begin VB.ListBox ListaConta 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4935
            Left            =   150
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   30
            Top             =   240
            Width           =   11000
         End
      End
      Begin VB.Frame FraSel 
         Height          =   1300
         Left            =   4550
         TabIndex        =   19
         Top             =   4900
         Width           =   6700
         Begin VB.CommandButton CmdMultipla 
            Height          =   960
            Left            =   5040
            Picture         =   "FrmContRazaoAnt.frx":2AD0
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   210
            Width           =   1500
         End
         Begin VB.TextBox TxtContaMax 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   2995
            MaxLength       =   13
            TabIndex        =   27
            Top             =   700
            Width           =   1700
         End
         Begin VB.TextBox TxtContaMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1200
            MaxLength       =   13
            TabIndex        =   25
            Top             =   700
            Width           =   1600
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   2995
            MaxLength       =   10
            TabIndex        =   23
            Top             =   300
            Width           =   1700
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   21
            Top             =   300
            Width           =   1600
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   210
            Left            =   2850
            TabIndex        =   26
            Top             =   705
            Width           =   90
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Classificação:"
            Height          =   210
            Left            =   75
            TabIndex        =   24
            Top             =   705
            Width           =   1020
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   210
            Left            =   2850
            TabIndex        =   22
            Top             =   300
            Width           =   90
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Data  :"
            Height          =   210
            Left            =   75
            TabIndex        =   20
            Top             =   300
            Width           =   465
         End
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4750
         Left            =   60
         TabIndex        =   1
         Top             =   180
         Width           =   11235
         _Version        =   65536
         _ExtentX        =   19817
         _ExtentY        =   8378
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
         Begin VB.CheckBox ChkSemMovZer 
            Caption         =   "EMITIR CONTAS SEM MOVIMENTOS E SEM SALDOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Left            =   200
            TabIndex        =   40
            Top             =   4200
            Width           =   4000
         End
         Begin VB.CheckBox ChkSemMov 
            Caption         =   "EMITIR CONTAS SEM MOVIMENTOS  MAS COM SALDOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Left            =   200
            TabIndex        =   39
            Top             =   3950
            Value           =   1  'Checked
            Width           =   4000
         End
         Begin VB.CheckBox ChkCcustoOK 
            Caption         =   "SEPARADO POR CENTRO DE CUSTO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Left            =   200
            TabIndex        =   38
            Top             =   3700
            Width           =   4000
         End
         Begin VB.CheckBox ChkMatricial 
            Caption         =   "Formato Texto"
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
            Height          =   300
            Left            =   1170
            TabIndex        =   37
            Top             =   3330
            Width           =   2115
         End
         Begin VB.CheckBox ChkDiario 
            Caption         =   "O RELATÓRIO NECESSITA DE SUB-TOTALIZAÇÃO DIÁRIA"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Left            =   200
            TabIndex        =   41
            Top             =   4450
            Value           =   1  'Checked
            Width           =   4200
         End
         Begin Threed.SSFrame FraRelatorio 
            Height          =   3165
            Left            =   30
            TabIndex        =   2
            ToolTipText     =   "Duplo click para trocar nomes"
            Top             =   105
            Width           =   4395
            _Version        =   65536
            _ExtentX        =   7752
            _ExtentY        =   5583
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
               Height          =   2370
               Left            =   180
               Sorted          =   -1  'True
               TabIndex        =   3
               Top             =   360
               Width           =   4035
            End
            Begin VB.Label LblRel 
               Alignment       =   2  'Center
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
               ForeColor       =   &H000000FF&
               Height          =   285
               Left            =   180
               TabIndex        =   36
               Top             =   2760
               Width           =   4035
            End
         End
         Begin Threed.SSFrame FraSelecao 
            Height          =   4600
            Left            =   4470
            TabIndex        =   4
            Top             =   100
            Width           =   6650
            _Version        =   65536
            _ExtentX        =   11730
            _ExtentY        =   8114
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
            Begin VB.ListBox ListaEmpresa 
               Height          =   900
               Left            =   120
               Sorted          =   -1  'True
               TabIndex        =   46
               Top             =   375
               Width           =   3000
            End
            Begin VB.ListBox ListaEmpresaSelecionado 
               Height          =   900
               Left            =   3550
               Sorted          =   -1  'True
               TabIndex        =   45
               Top             =   375
               Width           =   3000
            End
            Begin VB.PictureBox CmdNenhumEmpresa 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   3200
               Picture         =   "FrmContRazaoAnt.frx":3E82
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   44
               ToolTipText     =   "RemoverTodos da Seleção"
               Top             =   720
               Width           =   300
            End
            Begin VB.PictureBox CmdTodosEmpresa 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   3200
               Picture         =   "FrmContRazaoAnt.frx":404C
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   43
               ToolTipText     =   "Selecionar Todos"
               Top             =   420
               Width           =   300
            End
            Begin VB.PictureBox CmdLoteTodos 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   3200
               Picture         =   "FrmContRazaoAnt.frx":4216
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   14
               ToolTipText     =   "Selecionar Todos"
               Top             =   3195
               Width           =   300
            End
            Begin VB.PictureBox CmdLoteNenhum 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   3200
               Picture         =   "FrmContRazaoAnt.frx":43E0
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   15
               ToolTipText     =   "Remover Todos da Seleção"
               Top             =   3495
               Width           =   300
            End
            Begin VB.ListBox ListaLoteSelecionado 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   3550
               Sorted          =   -1  'True
               TabIndex        =   18
               Top             =   3345
               Width           =   3000
            End
            Begin VB.ListBox ListaLote 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   885
               Left            =   120
               Sorted          =   -1  'True
               TabIndex        =   13
               Top             =   3345
               Width           =   3000
            End
            Begin VB.PictureBox CmdLoteOk 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   3200
               Picture         =   "FrmContRazaoAnt.frx":45AA
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   16
               ToolTipText     =   "Confirmar a Seleção dos Centros de Custos"
               Top             =   3795
               Width           =   300
            End
            Begin VB.PictureBox CmdCCustoOk 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   3200
               Picture         =   "FrmContRazaoAnt.frx":4774
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   9
               ToolTipText     =   "Confirmar a Seleção dos Centros de Custos"
               Top             =   1950
               Width           =   300
            End
            Begin VB.ListBox ListaCCusto 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1500
               Left            =   120
               Sorted          =   -1  'True
               TabIndex        =   6
               Top             =   1545
               Width           =   3000
            End
            Begin VB.ListBox ListaCCustoSelecionado 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1500
               Left            =   3550
               Sorted          =   -1  'True
               TabIndex        =   11
               Top             =   1545
               Width           =   3000
            End
            Begin VB.PictureBox CmdCCustoNenhum 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   3200
               Picture         =   "FrmContRazaoAnt.frx":493E
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   8
               ToolTipText     =   "Remover Todos da Seleção"
               Top             =   1650
               Width           =   300
            End
            Begin VB.PictureBox CmdCCustoTodos 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   3200
               Picture         =   "FrmContRazaoAnt.frx":4B08
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   7
               ToolTipText     =   "Selecionar Todos"
               Top             =   1350
               Width           =   300
            End
            Begin VB.Label Label8 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "EMPRESAS Origem dos Lançamentos"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   120
               TabIndex        =   48
               Top             =   120
               Width           =   2985
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "SELECIONADAS"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   3555
               TabIndex        =   47
               Top             =   120
               Width           =   2985
            End
            Begin VB.Label Label3 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "SELECIONADOS"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   3550
               TabIndex        =   17
               Top             =   3150
               Width           =   3000
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "LOTES"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   120
               TabIndex        =   12
               Top             =   3150
               Width           =   3000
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
               Left            =   120
               TabIndex        =   33
               Top             =   4260
               Width           =   6615
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "CENTRO DE CUSTOS"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   120
               TabIndex        =   5
               Top             =   1335
               Width           =   3000
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "SELECIONADOS"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   3555
               TabIndex        =   10
               Top             =   1335
               Width           =   3000
            End
         End
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   600
         Left            =   2460
         TabIndex        =   34
         ToolTipText     =   "Sair"
         Top             =   5625
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3519
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmContRazaoAnt.frx":4CD2
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   150
         TabIndex        =   35
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5625
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3519
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmContRazaoAnt.frx":4FEC
      End
      Begin VB.Image ImageTrue 
         Height          =   480
         Left            =   2250
         Picture         =   "FrmContRazaoAnt.frx":58C6
         Top             =   5430
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image ImageFalse 
         Height          =   480
         Left            =   2250
         Picture         =   "FrmContRazaoAnt.frx":6190
         Top             =   4980
         Visible         =   0   'False
         Width           =   480
      End
   End
End
Attribute VB_Name = "FrmContRazaoAnt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RelTitulo(12) As String
Dim RelRpt(12) As String
Dim Titulo As String
Dim FiltroConta As Boolean

Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    Filtrar
    ListaEmpresa.SetFocus
End Sub

Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    Filtrar
    ListaEmpresaSelecionado.SetFocus
End Sub

Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    FraMul.Left = 30
    FraMul.Top = FraCod.Top
    FraMul.Visible = False
    CmdNovoFiltro(0).Visible = False
    CmdNovoFiltro(1).Visible = False
    CmdNovoFiltro(0).Top = CmdImpOK.Top
    CmdNovoFiltro(1).Top = CmdImpOK.Top
    CmdNovoFiltro(0).Left = 4770
    CmdNovoFiltro(1).Left = 7080
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    ListaRelatorio_Click
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    ChkDiario.Value = 1
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageFalse: CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    TxtDataMin = DataIni
    TxtDataMax = DataFin
    '****************************************************************************************************************************
    
    '**************** Empresa Origem Dos Lançamentos*****************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <='50'" + Chr(13)
    If EmpresaContabilOk = True Then SQL = SQL + " AND   Codigo IN (SELECT Associacao FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase("Contabilidade")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '***************************************************************************************************************************
    Filtrar
    TxtDataMin.SetFocus
    FiltroConta = False
End Sub
Private Sub ChkMatricial_Click()
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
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
            If ChkMatricial.Value = 1 Then
               Rpt = Rpt + "T"
            End If
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub

Private Sub ListaEmpresa_DblClick()

    Lista = ListaEmpresa
    Posicao = ListaEmpresa.ListIndex
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    If Posicao > ListaEmpresa.ListCount - 1 Then Posicao = ListaEmpresa.ListCount - 1
    ListaEmpresa.ListIndex = Posicao
    Filtrar
    ListaEmpresa.SetFocus
    
End Sub

Private Sub ListaEmpresaSelecionado_DblClick()
    Posicao = ListaEmpresaSelecionado.ListIndex
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    If Posicao > ListaEmpresaSelecionado.ListCount - 1 Then Posicao = ListaEmpresaSelecionado.ListCount - 1
    ListaEmpresaSelecionado.ListIndex = Posicao
    Filtrar
    ListaEmpresaSelecionado.SetFocus
End Sub

Private Sub ListaRelatorio_Click()
   LblRel = Trim(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 40))
End Sub
Private Sub CmdMultipla_Click()
'*********************************************************************************************************************************
'********************************************* SELEÇÃO MULTIPLA ******************************************************************
'*********************************************************************************************************************************
    CmdNovoFiltro(0).Top = CmdImpOK.Top
    CmdNovoFiltro(1).Top = CmdImpOK.Top
    CmdNovoFiltro(0).Left = 2460
    CmdNovoFiltro(1).Left = 4770
    CmdImpCancel.Left = 9260
    '*********************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    FiltroConta = False
    FraSel.Visible = False
    FraMul.Visible = True
    CmdOK.Visible = False
    CmdNovoFiltro(0).Visible = True
    CmdNovoFiltro(1).Visible = True
    DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Classificacao ,Descricao" + Chr(13)
    SQL = SQL + " FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE  Classificacao " + MSqlStrBt(TxtContaMin, TxtContaMax) + Chr(13)
    SQL = SQL + " AND    Redutor IN (" + Chr(13)
    SQL = SQL + "                    SELECT Debite FROM ContLancamento  " + Chr(13)
    SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT Classificacao ,Descricao" + Chr(13)
    SQL = SQL + " FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE  Classificacao " + MSqlStrBt(TxtContaMin, TxtContaMax) + Chr(13)
    SQL = SQL + " AND    Redutor IN (" + Chr(13)
    SQL = SQL + "                    SELECT Credite FROM ContLancamento  " + Chr(13)
    SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaConta.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = Left(TblCons("Classificacao"), 6) + " " + Left(TblCons("Descricao") + Space(50), 50) + Right(TblCons("Classificacao"), 7)
            ListaConta.AddItem (MNull(Ms))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
    ListaConta.SetFocus
End Sub
Private Sub CmdNovoFiltro_Click(Index As Integer)
    CmdImpCancel.Left = 2460
    If Index = 0 Then
        '****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroConta"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroConta" + Chr(13)
        SQL = SQL + " ("
        SQL = SQL + " Conta       VARCHAR2(7)  " + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
        FiltroConta = False
        For A = 0 To ListaConta.ListCount - 1
            If ListaConta.Selected(A) Then
                Conta = Right(ListaConta.List(A), 7)
                FiltroConta = True
               SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroConta  NOLOGGING (Conta) VALUES (" + MSqlStr(Conta) + ")"
               AbreTabela.SqlSELECT (SQL)
            End If
        Next A
        '****************************************************************************************************************************
        SQL = " CREATE INDEX IX_Conta ON " + "T" + UsuarioCodigo + "_FiltroConta (Conta) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        ListaConta.Clear
        '****************************************************************************************************************************
        FraSel.Visible = True
        FraMul.Visible = False
        CmdOK.Visible = True
        CmdNovoFiltro(0).Visible = False
        CmdNovoFiltro(1).Visible = False
        '****************************************************************************************************************************
        CmdMultipla.SetFocus
    End If
    If Index = 1 Then
        FiltroConta = False
        ListaConta.Clear
        '****************************************************************************************************************************
        FraSel.Visible = True
        FraMul.Visible = False
        CmdOK.Visible = True
        CmdNovoFiltro(0).Visible = False
        CmdNovoFiltro(1).Visible = False
        '****************************************************************************************************************************
        TxtContaMin.SetFocus
        '****************************************************************************************************************************
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** Lote *************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaLote()
    '****************************************************************************************************************************
    ListaLote.Clear
    ListaLoteSelecionado.Clear
    If ListaCCustoSelecionado.ListCount = 0 Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT L.Lote AS Lote " + Chr(13)
    SQL = SQL + " FROM ContLancamento L, ContLancamentoCCusto C," + Chr(13)
    SQL = SQL + " ContPlano P" + Chr(13)
    SQL = SQL + " WHERE L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + " AND   L.Empresa  = P.Empresa" + Chr(13)
    SQL = SQL + " AND   (L.Debite  = P.Redutor OR L.Credite = P.Redutor)" + Chr(13)
    SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data BETWEEN " + MSqlDat(MDataPri(TxtDataMin)) + " AND " + MSqlDat(MDataUlt(TxtDataMax)) + Chr(13)
    SQL = SQL + " AND   P.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
    SQL = SQL + PLstSel("A", ListaCCustoSelecionado, 5, "R", False, "C.CCusto") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    SQL = SQL + " GROUP BY L.Lote"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaLote.AddItem (TblCons("Lote"))
            TblCons.MoveNext
        Wend
    Else
        MsgBox " Não existem Lotes de Lançamentos Contábeis para os Parâmetros Selecionados", vbInformation, "Atenção"
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaLote_Click()
    LblDisp = ListaLote
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageFalse: CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaLote_DblClick()
    Lista = ListaLote
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaLoteSelecionado.AddItem (Lista)
    '****************************************************************************************************************************
    ListaLote.RemoveItem (ListaLote.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaLote.SetFocus
End Sub
Private Sub ListaLoteSelecionado_Click()
    LblDisp = ListaLoteSelecionado
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageFalse: CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaLoteSelecionado_DblClick()
    Lista = ListaLoteSelecionado
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaLote.AddItem (Lista)
    '****************************************************************************************************************************
    ListaLoteSelecionado.RemoveItem (ListaLoteSelecionado.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaLoteSelecionado.SetFocus
End Sub
Private Sub CmdLoteTodos_Click()
    For A = 0 To ListaLote.ListCount - 1
        ListaLoteSelecionado.AddItem (ListaLote.List(A))
    Next A
    ListaLote.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageFalse: CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    ListaLoteSelecionado.SetFocus
End Sub
Private Sub CmdLoteNenhum_Click()
    For A = 0 To ListaLoteSelecionado.ListCount - 1
        ListaLote.AddItem (ListaLoteSelecionado.List(A))
    Next A
    ListaLoteSelecionado.Clear
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageFalse: CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaLote.SetFocus
End Sub
Private Sub CmdLoteOk_Click()
    If ListaLoteSelecionado.ListCount = 0 Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroLote"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroLote" + Chr(13)
    SQL = SQL + " ("
    'SQL = SQL + " Lote       VARCHAR2(5)  " + Chr(13)
    SQL = SQL + " Lote       VARCHAR2(6)  " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    For A = 0 To ListaLoteSelecionado.ListCount - 1
       SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroLote  NOLOGGING (Lote) VALUES (" + MSqlStr(Right(ListaLoteSelecionado.List(A), 6)) + ")"
       AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Lote ON " + "T" + UsuarioCodigo + "_FiltroLote (Lote) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageTrue
    CmdImpOK.Enabled = True
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** CCUSTO ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaCCusto()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaCCusto.Clear
    ListaCCustoSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadCCusto  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT CCusto" + Chr(13)
    SQL = SQL + "            FROM ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "            WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "            AND   Classificacao " + MSqlStrBt(TxtContaMin, TxtContaMax) + Chr(13)
    SQL = SQL + "            GROUP BY CCusto " + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " ORDER BY Nome,Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaCCusto.AddItem TblCons("Nome") + "/" + TblCons("Codigo")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaCCusto_Click()
    LblDisp = ListaCCusto
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageFalse: CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaCCusto_DblClick()
    Lista = ListaCCusto
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaCCustoSelecionado.AddItem (Lista)
    '****************************************************************************************************************************
    ListaCCusto.RemoveItem (ListaCCusto.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaCCusto.SetFocus
End Sub
Private Sub ListaCCustoSelecionado_Click()
    LblDisp = ListaCCustoSelecionado
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageFalse: CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaCCustoSelecionado_DblClick()
    Lista = ListaCCustoSelecionado
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaCCusto.AddItem (Lista)
    '****************************************************************************************************************************
    ListaCCustoSelecionado.RemoveItem (ListaCCustoSelecionado.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaCCustoSelecionado.SetFocus
End Sub
Private Sub CmdCCustoTodos_Click()
    For A = 0 To ListaCCusto.ListCount - 1
        ListaCCustoSelecionado.AddItem (ListaCCusto.List(A))
    Next A
    ListaCCusto.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageFalse: CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    ListaCCustoSelecionado.SetFocus
End Sub
Private Sub CmdCCustoNenhum_Click()
    For A = 0 To ListaCCustoSelecionado.ListCount - 1
        ListaCCusto.AddItem (ListaCCustoSelecionado.List(A))
    Next A
    ListaCCustoSelecionado.Clear
    '****************************************************************************************************************************
    CmdImpOK.Picture = ImageFalse: CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaCCusto.SetFocus
End Sub
Private Sub CmdCCustoOk_Click()
    If ListaCCustoSelecionado.ListCount = 0 Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroCCusto"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroCCusto" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " CCusto       VARCHAR2(5)  " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    For A = 0 To ListaCCustoSelecionado.ListCount - 1
       SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroCCusto  NOLOGGING (CCusto) VALUES (" + MSqlStr(Right(ListaCCustoSelecionado.List(A), 5)) + ")"
       AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CCusto ON " + "T" + UsuarioCodigo + "_FiltroCCusto (CCusto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
     '****************************************************************************************************************************
    CarregaLote
End Sub
Private Sub Filtrar()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT MIN(Classificacao) AS Minimo FROM (" + Chr(13)
    SQL = SQL + "                           SELECT MIN(P.Classificacao) AS Classificacao" + Chr(13)
    SQL = SQL + "                           FROM ContLancamento L , ContPlano P" + Chr(13)
    SQL = SQL + "                           WHERE   L.Empresa  = P.Empresa " + Chr(13)
    SQL = SQL + "                           AND     L.Debite = P.Redutor " + Chr(13)
    SQL = SQL + "                           AND     P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                           AND     P.Classificacao >= " + MSqlStr("0") + Chr(13)
    SQL = SQL + "                           AND     P.Redutor > " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + "                           AND     P.Elementar >= " + MSqlStr("E") + Chr(13)
    SQL = SQL + "                           AND     L.Data " + MSqlDatBt(MDataPri(TxtDataMin), MDataUlt(TxtDataMax)) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    SQL = SQL + "                           UNION " + Chr(13)
    SQL = SQL + "                           SELECT MIN(P.Classificacao) AS Classificacao" + Chr(13)
    SQL = SQL + "                           FROM ContLancamento L , ContPlano P" + Chr(13)
    SQL = SQL + "                           WHERE   L.Empresa  = P.Empresa " + Chr(13)
    SQL = SQL + "                           AND     L.Credite = P.Redutor " + Chr(13)
    SQL = SQL + "                           AND     P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                           AND     P.Classificacao >= " + MSqlStr("0") + Chr(13)
    SQL = SQL + "                           AND     P.Redutor > " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + "                           AND     P.Elementar >= " + MSqlStr("E") + Chr(13)
    SQL = SQL + "                           AND     L.Data " + MSqlDatBt(MDataPri(TxtDataMin), MDataUlt(TxtDataMax)) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    SQL = SQL + "                          )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtContaMin = MNull(TblCons("Minimo"))
    TxtContaMin_LostFocus
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Classificacao) AS Maximo FROM (" + Chr(13)
    SQL = SQL + "                           SELECT MAX(P.Classificacao) AS Classificacao" + Chr(13)
    SQL = SQL + "                           FROM ContLancamento L , ContPlano P" + Chr(13)
    SQL = SQL + "                           WHERE   L.Empresa  = P.Empresa " + Chr(13)
    SQL = SQL + "                           AND     L.Debite = P.Redutor " + Chr(13)
    SQL = SQL + "                           AND     P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                           AND     P.Classificacao >= " + MSqlStr("0") + Chr(13)
    SQL = SQL + "                           AND     P.Redutor > " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + "                           AND     P.Elementar >= " + MSqlStr("E") + Chr(13)
    SQL = SQL + "                           AND     L.Data " + MSqlDatBt(MDataPri(TxtDataMin), MDataUlt(TxtDataMax)) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    SQL = SQL + "                           UNION " + Chr(13)
    SQL = SQL + "                           SELECT MAX(P.Classificacao) AS Classificacao" + Chr(13)
    SQL = SQL + "                           FROM ContLancamento L , ContPlano P" + Chr(13)
    SQL = SQL + "                           WHERE   L.Empresa  = P.Empresa " + Chr(13)
    SQL = SQL + "                           AND     L.Credite = P.Redutor " + Chr(13)
    SQL = SQL + "                           AND     P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                           AND     P.Classificacao >= " + MSqlStr("0") + Chr(13)
    SQL = SQL + "                           AND     P.Redutor > " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + "                           AND     P.Elementar >= " + MSqlStr("E") + Chr(13)
    SQL = SQL + "                           AND     L.Data " + MSqlDatBt(MDataPri(TxtDataMin), MDataUlt(TxtDataMax)) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    SQL = SQL + "                          )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtContaMax = MNull(TblCons("Maximo"))
    Set TblCons = Nothing
    TxtContaMax_LostFocus
    '****************************************************************************************************************************
    If TxtContaMin = "" Then CmdOK.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
   '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    If ListaCCustoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Centro de Custo ...", vbInformation, "Atenção"
        ListaCCusto.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   LIMPANDO TABELA ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoCCRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
     SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
     SQL = SQL + " ("
     SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
     SQL = SQL + " Filtro        VARCHAR2(100)," + Chr(13)
     SQL = SQL + " Contas        VARCHAR2(100)," + Chr(13)
     '*******Alteração Renato 30/08/2011 Campo Origem***********'
     SQL = SQL + " Origem        VARCHAR2(100)" + Chr(13)
     SQL = SQL + " )"
     AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
     DtPeriodo = "PERIODO......:" + TxtDataMin + " a " + TxtDataMax
     FxClassif = "CLASSIFICACAO:" + Me.TxtContaMin + " a " + TxtContaMax
     OrigemSelecionada = ""
     
     For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If OrigemSelecionada = "" Then
            OrigemSelecionada = "ORIGEM LANCTO:" + Trim(Left(ListaEmpresaSelecionado.List(A), 2))
        Else
            OrigemSelecionada = OrigemSelecionada + "," + Trim(Left(ListaEmpresaSelecionado.List(A), 2))
        End If
     Next A
     
     SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
     SQL = SQL + " (Empresa,Filtro,Contas,Origem)" + Chr(13)
     SQL = SQL + " VALUES ("
     SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
     SQL = SQL + " " + MSqlStr(DtPeriodo) + "," + Chr(13)
     SQL = SQL + " " + MSqlStr(FxClassif) + "," + Chr(13)
     SQL = SQL + " " + MSqlStr(OrigemSelecionada) + Chr(13)
     SQL = SQL + " " + ")"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     Me.Caption = Titulo + "   GERANDO LANÇAMENTOS DE DÉBITOS ..."
     '****************************************************************************************************************************
     SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContrazaoRel" + Chr(13)
     SQL = SQL + " NOLOGGING" + Chr(13)
     SQL = SQL + " AS  " + Chr(13)
     SQL = SQL + " SELECT  " + Chr(13)
     SQL = SQL + " L.Registro AS Registro ," + Chr(13)
     SQL = SQL + " L.Data AS Data ," + Chr(13)
     SQL = SQL + " L.Empresa AS Empresa ," + Chr(13)
     SQL = SQL + " L.Lote AS Lote ," + Chr(13)
     SQL = SQL + " (CASE" + Chr(13)
     SQL = SQL + "     WHEN" + Chr(13)
     SQL = SQL + "         INSTR(L.Historico,UPPER('Doc.N.')) <> 0" + Chr(13)
     SQL = SQL + "     THEN" + Chr(13)
     SQL = SQL + "         SUBSTR(L.Historico, INSTR(L.Historico, UPPER('Doc.N.')) + 6, 9)" + Chr(13)
     SQL = SQL + "     ELSE" + Chr(13)
     SQL = SQL + "         '         '" + Chr(13)
     SQL = SQL + "     END" + Chr(13)
     SQL = SQL + " ) AS Documento ," + Chr(13)
     SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
     SQL = SQL + " P.Classificacao  AS Classificacao ," + Chr(13)
     SQL = SQL + " P.Descricao AS Descricao ," + Chr(13)
     SQL = SQL + " X.Classificacao  AS Classificacaocpartida ," + Chr(13)
     SQL = SQL + " X.Descricao AS Descricaocpartida ," + Chr(13)
     SQL = SQL + " L.Historico AS Historico ," + Chr(13)
     SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
     SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
     SQL = SQL + " C.Valor AS VrDebite ," + Chr(13)
     SQL = SQL + " 0 AS VrCredite ," + Chr(13)
     SQL = SQL + " 0 AS VrAtual ," + Chr(13)
     SQL = SQL + " 0 AS VrAtualCCusto ," + Chr(13)
     SQL = SQL + " L.Origem AS Origem" + Chr(13)
     SQL = SQL + " FROM" + Chr(13)
     SQL = SQL + " ContLancamento L," + Chr(13)
     SQL = SQL + " ContLancamentoCCusto C," + Chr(13)
     SQL = SQL + " ContPlano P," + Chr(13)
     SQL = SQL + " ContPlano X" + Chr(13)
     SQL = SQL + " WHERE L.Empresa = C.Empresa" + Chr(13)
     SQL = SQL + " AND    L.Registro = C.Registro" + Chr(13)
     SQL = SQL + " AND    L.Empresa  = P.Empresa" + Chr(13)
     SQL = SQL + " AND    L.Debite   = P.Redutor" + Chr(13)
     SQL = SQL + " AND    L.Empresa  = X.Empresa" + Chr(13)
     SQL = SQL + " AND    L.Credite  = X.Redutor" + Chr(13)
     SQL = SQL + " AND    L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
     '*****Alteração Renato 01/08/2011 A função da biblioteca estava dando erro******************'''
     'SQL = SQL + PLstSel("A", ListaLoteSelecionado, 6, "L", False, "L.Lote") + Chr(13)
     'Alterado por Erro do Oracle*************************************************************************************
     SQL = SQL + " AND EXISTS( SELECT 1 FROM " + "T" + UsuarioCodigo + "_FiltroLote" + Chr(13)
     SQL = SQL + " WHERE " + "T" + UsuarioCodigo + "_FiltroLote.Lote=L.Lote) " + Chr(13)
     '****************************************************************************************************************'
'     LoteSelecionado = ""
'     For A = 0 To ListaLoteSelecionado.ListCount - 1
'        If LoteSelecionado = "" Then
'            LoteSelecionado = MSqlStr(Left(ListaLoteSelecionado.List(A), 6))
'        Else
'            LoteSelecionado = LoteSelecionado + "," + MSqlStr(Left(ListaLoteSelecionado.List(A), 6))
'        End If
'     Next A
'     SQL = SQL + " AND  L.LOTE IN(" + LoteSelecionado + ")" + Chr(13)
     '********************Fim Alteração*****************************************************************'
     SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
     SQL = SQL + PLstSel("A", ListaCCustoSelecionado, 5, "R", False, "C.CCusto") + Chr(13)
     SQL = SQL + " AND    L.Data " + MSqlDatBt(MDataPri(TxtDataMin), MDataUlt(TxtDataMax)) + Chr(13)
     SQL = SQL + " AND    P.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
     SQL = SQL + " AND    C.DC = " + MSqlStr("D") + Chr(13)
     If ChkCcustoOK.Value = 1 Then
        SQL = SQL + " AND  C.CCusto IN (SELECT CCusto  FROM " + "T" + UsuarioCodigo + "_FiltroCCusto)" + Chr(13)
     End If
     If FiltroConta = True Then
        SQL = SQL + " AND  P.Redutor IN (SELECT Conta  FROM " + "T" + UsuarioCodigo + "_FiltroConta)" + Chr(13)
     End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   GERANDO LANÇAMENTOS DE CREDITOS ..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT  " + Chr(13)
    SQL = SQL + " L.Registro AS Registro ," + Chr(13)
    SQL = SQL + " L.Data AS Data ," + Chr(13)
    SQL = SQL + " L.Empresa AS Empresa ," + Chr(13)
    SQL = SQL + " L.Lote AS Lote ," + Chr(13)
    SQL = SQL + " (CASE" + Chr(13)
    SQL = SQL + "     WHEN" + Chr(13)
    SQL = SQL + "         INstr(L.Historico,Upper('Doc.N.')) <> 0" + Chr(13)
    SQL = SQL + "     THEN" + Chr(13)
    SQL = SQL + "         Substr(L.Historico, INstr(L.Historico, Upper('Doc.N.')) + 6, 9)" + Chr(13)
    SQL = SQL + "     ELSE" + Chr(13)
    SQL = SQL + "         '         '" + Chr(13)
    SQL = SQL + "     END" + Chr(13)
    SQL = SQL + " ) AS Documento ," + Chr(13)
    SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
    SQL = SQL + " P.Classificacao  AS Classificacao ," + Chr(13)
    SQL = SQL + " P.Descricao AS Descricao ," + Chr(13)
    SQL = SQL + " X.Classificacao  AS Classificacaocpartida ," + Chr(13)
    SQL = SQL + " X.Descricao AS Descricaocpartida ," + Chr(13)
    SQL = SQL + " L.Historico AS Historico ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
    SQL = SQL + " 0 AS VrCredite ," + Chr(13)
    SQL = SQL + " C.Valor AS VrDebite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual ," + Chr(13)
    SQL = SQL + " 0 AS VrAtualCCusto ," + Chr(13)
    SQL = SQL + " L.Origem AS Origem" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " ContLancamento L," + Chr(13)
    SQL = SQL + " ContLancamentoCCusto C," + Chr(13)
    SQL = SQL + " ContPlano P," + Chr(13)
    SQL = SQL + " ContPlano X" + Chr(13)
    SQL = SQL + " WHERE L.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = P.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Credite  = P.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = X.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Debite   = X.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
     '*****Alteração Renato 01/08/2011 a função estava dando erro******************'''
    'SQL = SQL + PLstSel("A", ListaLoteSelecionado, 6, "L", False, "L.Lote") + Chr(13)
'    LoteSelecionado = ""
'    For A = 0 To ListaLoteSelecionado.ListCount - 1
'       If LoteSelecionado = "" Then
'           LoteSelecionado = MSqlStr(Left(ListaLoteSelecionado.List(A), 6))
'       Else
'           LoteSelecionado = LoteSelecionado + "," + MSqlStr(Left(ListaLoteSelecionado.List(A), 6))
'       End If
'    Next A
'    SQL = SQL + " AND  L.LOTE IN(" + LoteSelecionado + ")" + Chr(13)
    '****** Fim Alteração***************************************************************'''
    
    'Alterado por Erro do Oracle*************************************************************************************
    SQL = SQL + " AND EXISTS( SELECT 1 FROM " + "T" + UsuarioCodigo + "_FiltroLote" + Chr(13)
    SQL = SQL + " WHERE " + "T" + UsuarioCodigo + "_FiltroLote.Lote=L.Lote) " + Chr(13)
     '****************************************************************************************************************'
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    SQL = SQL + PLstSel("A", ListaCCustoSelecionado, 5, "R", False, "C.CCusto") + Chr(13)
    SQL = SQL + " AND    L.Data " + MSqlDatBt(MDataPri(TxtDataMin), MDataUlt(TxtDataMax)) + Chr(13)
    SQL = SQL + " AND    P.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
    SQL = SQL + " AND    C.DC = " + MSqlStr("C") + Chr(13)
    If ChkCcustoOK.Value = 1 Then
       SQL = SQL + " AND  C.CCusto IN (SELECT CCusto  FROM " + "T" + UsuarioCodigo + "_FiltroCCusto)" + Chr(13)
    End If
    If FiltroConta = True Then
       SQL = SQL + " AND  P.Redutor IN (SELECT Conta  FROM " + "T" + UsuarioCodigo + "_FiltroConta)" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkSemMov.Value = 1 Then
        'For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        A = 0
        Do
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
            SQL = SQL + " NOLOGGING" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + MSqlStr("0000000000") + " AS Registro ," + Chr(13)
            SQL = SQL + MSqlDat(TblWorkEmp("Data")) + " AS Data ," + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS Lote ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS Documento ," + Chr(13)
            SQL = SQL + MSqlStr("00000") + " AS CCusto ," + Chr(13)
            SQL = SQL + " Classificacao ," + Chr(13)
            SQL = SQL + " Descricao ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS ClassificacaoCPartida ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS DescricaoCPartida ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS Historico ," + Chr(13)
            SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
            SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
            SQL = SQL + " 0 AS VrDebite ," + Chr(13)
            SQL = SQL + " 0 AS VrCredite ," + Chr(13)
            SQL = SQL + " 0 AS VrAtual ," + Chr(13)
            SQL = SQL + " 0 AS VrAtualCCusto " + Chr(13)
            If ListaEmpresaSelecionado.ListCount > 0 Then
                OrigemSelecionada = Trim(Left(ListaEmpresaSelecionado.List(A), 2))
                SQL = SQL + ", " + MSqlStr(OrigemSelecionada) + " AS Origem " + Chr(13)
            Else
                SQL = SQL + ", '' AS Origem " + Chr(13)
            End If
            SQL = SQL + " FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
            SQL = SQL + " AND   Classificacao NOT IN (SELECT Classificacao FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel)" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
            SQL = SQL + " NOLOGGING" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + MSqlStr("0000000000") + " AS Registro ," + Chr(13)
            SQL = SQL + MSqlDat(TblWorkEmp("Data")) + " AS Data ," + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS Lote ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS Documento ," + Chr(13)
            SQL = SQL + MSqlStr("00000") + " AS CCusto ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS ClassificacaoCPartida ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS DescricaoCPartida ," + Chr(13)
            SQL = SQL + " Classificacao ," + Chr(13)
            SQL = SQL + " Descricao ," + Chr(13)
            SQL = SQL + MSqlStr(" ") + " AS Historico ," + Chr(13)
            SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
            SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
            SQL = SQL + " 0 AS VrDebite ," + Chr(13)
            SQL = SQL + " 0 AS VrCredite ," + Chr(13)
            SQL = SQL + " 0 AS VrAtual ," + Chr(13)
            SQL = SQL + " 0 AS VrAtualCCusto " + Chr(13)
            If ListaEmpresaSelecionado.ListCount > 0 Then
                OrigemSelecionada = Trim(Left(ListaEmpresaSelecionado.List(A), 2))
                SQL = SQL + ", " + MSqlStr(OrigemSelecionada) + " AS Origem " + Chr(13)
            Else
                SQL = SQL + ", '' AS Origem " + Chr(13)
            End If
            SQL = SQL + " FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
            SQL = SQL + " AND   Classificacao NOT IN (SELECT ClassificacaoCPartida FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel)" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            A = A + 1
        Loop While Not A > ListaEmpresaSelecionado.ListCount - 1
        'Next
    End If
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   GERANDO INDICE DE CLASSIFICAÇÃO ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classificacao ON " + "T" + UsuarioCodigo + "_ContRazaoRel (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    If ChkCcustoOK.Value = 1 = True Then
        '****************************************************************************************************************************
         Me.Caption = Titulo + "   GERANDO INDICE DE CENTRO DE CUSTO..."
         '****************************************************************************************************************************
         SQL = " CREATE INDEX CCusto ON " + "T" + UsuarioCodigo + "_ContRazaoRel (CCusto) COMPUTE STATISTICS NOLOGGING"
         AbreTabela.SqlSELECT (SQL)
         '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   TOTALIZANDO MOVIMENTOS DE CLASSIFICAÇÃO ..."
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " SUM(VrDebite) AS VrDebite ," + Chr(13)
    SQL = SQL + " SUM(VrCredite) AS VrCredite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual " + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " GROUP BY Classificacao " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   GERANDO INDICE DA TOTALIZAÇÃO DE CLASSIFICAÇÃO ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classificacao ON " + "T" + UsuarioCodigo + "_ContRazaoRelSdo (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   AJUSTANDO SALDO ANTERIOR DA TOTALIZAÇÃO DE CLASSIFICAÇÃO ..."
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrAnterior = (SELECT ContPlanoSaldo.SaldoInicial" + Chr(13)
    SQL = SQL + "             FROM " + Chr(13)
    SQL = SQL + "             ContPlanoSaldo" + Chr(13)
    SQL = SQL + "             WHERE" + Chr(13)
    SQL = SQL + "             ContPlanoSaldo.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "             AND " + Chr(13)
    SQL = SQL + "             ContPlanoSaldo.Classificacao = " + "T" + UsuarioCodigo + "_ContRazaoRelSdo.Classificacao " + Chr(13)
    SQL = SQL + "             AND" + Chr(13)
    SQL = SQL + "             ContPlanoSaldo.MesAno = " + MSqlStr(Left(MDataPri(TxtDataMin), 2) + Right(MDataUlt(TxtDataMin), 2)) + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (" + Chr(13)
    SQL = SQL + "              SELECT 1 " + Chr(13)
    SQL = SQL + "               FROM " + Chr(13)
    SQL = SQL + "               ContPlanoSaldo" + Chr(13)
    SQL = SQL + "               WHERE" + Chr(13)
    SQL = SQL + "               ContPlanoSaldo.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "               AND " + Chr(13)
    SQL = SQL + "               ContPlanoSaldo.Classificacao = " + "T" + UsuarioCodigo + "_ContRazaoRelSdo.Classificacao " + Chr(13)
    SQL = SQL + "               AND" + Chr(13)
    SQL = SQL + "               ContPlanoSaldo.MesAno = " + MSqlStr(Left(MDataPri(TxtDataMin), 2) + Right(MDataUlt(TxtDataMin), 2)) + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   AJUSTANDO SALDO ATUAL DA TOTALIZAÇÃO DE CLASSIFICAÇÃO ..."
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrAnterior = 0" + Chr(13)
    SQL = SQL + " WHERE VrAnterior IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrDebite = 0" + Chr(13)
    SQL = SQL + " WHERE VrDebite IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrCredite = 0" + Chr(13)
    SQL = SQL + " WHERE VrCredite IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrAtual = VrAnterior - VrDebite + VrCredite "
    AbreTabela.SqlSELECT (SQL)
    If ChkCcustoOK.Value = 1 Then
            '****************************************************************************************************************************
            Me.Caption = Titulo + "   TOTALIZANDO MOVIMENTOS DE CENTRO DE CUSTO ..."
            '****************************************************************************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC" + Chr(13)
            SQL = SQL + " NOLOGGING" + Chr(13)
            SQL = SQL + " AS  " + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " Classificacao ," + Chr(13)
            SQL = SQL + " CCusto ," + Chr(13)
            SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
            SQL = SQL + " SUM(VrDebite) AS VrDebite ," + Chr(13)
            SQL = SQL + " SUM(VrCredite) AS VrCredite ," + Chr(13)
            SQL = SQL + " 0 AS VrAtual " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
            SQL = SQL + " GROUP BY Classificacao,CCusto " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            Me.Caption = Titulo + "   GERANDO INDICE DA TOTALIZAÇÃO DE CENTRO DE CUSTO ..."
            '****************************************************************************************************************************
            SQL = " CREATE INDEX CCusto ON " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC (Classificacao,CCusto) COMPUTE STATISTICS NOLOGGING"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            Me.Caption = Titulo + "   AJUSTANDO SALDO ANTERIOR DA TOTALIZAÇÃO DE CENTRO DE CUSTO ..."
            '****************************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC SET " + Chr(13)
            SQL = SQL + " VrAnterior = (SELECT ContPlanoSaldoCC.SaldoInicial" + Chr(13)
            SQL = SQL + "             FROM " + Chr(13)
            SQL = SQL + "             ContPlanoSaldoCC" + Chr(13)
            SQL = SQL + "             WHERE" + Chr(13)
            SQL = SQL + "             ContPlanoSaldoCC.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            SQL = SQL + "             AND " + Chr(13)
            SQL = SQL + "             ContPlanoSaldoCC.Classificacao = " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC.Classificacao " + Chr(13)
            SQL = SQL + "             AND" + Chr(13)
            SQL = SQL + "             ContPlanoSaldoCC.CCusto = " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC.CCusto " + Chr(13)
            SQL = SQL + "             AND" + Chr(13)
            SQL = SQL + "             ContPlanoSaldoCC.MesAno = " + MSqlStr(Left(TxtDataMin, 2) + Right(TxtDataMin, 2)) + Chr(13)
            SQL = SQL + "            )" + Chr(13)
            SQL = SQL + " WHERE EXISTS (" + Chr(13)
            SQL = SQL + "              SELECT 1 " + Chr(13)
            SQL = SQL + "              FROM " + Chr(13)
            SQL = SQL + "              ContPlanoSaldoCC" + Chr(13)
            SQL = SQL + "              WHERE" + Chr(13)
            SQL = SQL + "              ContPlanoSaldoCC.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            SQL = SQL + "              AND " + Chr(13)
            SQL = SQL + "              ContPlanoSaldoCC.Classificacao = " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC.Classificacao " + Chr(13)
            SQL = SQL + "              AND" + Chr(13)
            SQL = SQL + "              ContPlanoSaldoCC.CCusto = " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC.CCusto " + Chr(13)
            SQL = SQL + "              AND" + Chr(13)
            SQL = SQL + "               ContPlanoSaldoCC.MesAno = " + MSqlStr(Left(MDataPri(TxtDataMin), 2) + Right(MDataUlt(TxtDataMin), 2)) + Chr(13)
            SQL = SQL + "              )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            Me.Caption = Titulo + "   AJUSTANDO SALDO ATUAL DA TOTALIZAÇÃO DE CENTRO DE CUSTO ..."
            '****************************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC SET " + Chr(13)
            SQL = SQL + " VrAnterior = 0" + Chr(13)
            SQL = SQL + " WHERE VrAnterior IS NULL"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC SET " + Chr(13)
            SQL = SQL + " VrDebite = 0" + Chr(13)
            SQL = SQL + " WHERE VrDebite IS NULL"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC SET " + Chr(13)
            SQL = SQL + " VrCredite = 0" + Chr(13)
            SQL = SQL + " WHERE VrCredite IS NULL"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC SET " + Chr(13)
            SQL = SQL + " VrAtual = VrAnterior - VrDebite + VrCredite "
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "DELETE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Classificacao < " + MSqlStr("10000000000-0")
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   EXCLUINDO LANÇAMENTOS ZERADOS ..."
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContRazaoRel " + Chr(13)
    SQL = SQL + " WHERE Classificacao < " + MSqlStr("10000000000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   EXCLUINDO SALDOS ZERADOS ..."
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo " + Chr(13)
    SQL = SQL + " WHERE Classificacao < " + MSqlStr("10000000000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   AJUSTANDO SALDOS DIARIOS ..."
    '****************************************************************************************************************************
    If ChkDiario.Value = 1 Then
        SQL = "SELECT ROWID, Classificacao ,CCusto,  VrDebite , VrCredite " + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
        SQL = SQL + " ORDER BY Classificacao , Data , Registro"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
          TblCons.MoveFirst
          AC = ""
          ACC = ""
          While Not (TblCons.EOF)
               If TblCons("Classificacao") <> AC Then
                    SQL = "SELECT SaldoInicial " + Chr(13)
                    SQL = SQL + " FROM " + Chr(13)
                    SQL = SQL + " ContPlanoSaldo" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND " + Chr(13)
                    'Teste Renato Correção Saldo Inicial para Razão retroativo 09/08/2011
                    'SQL = SQL + " MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                    SQL = SQL + " MesAno = " + MSqlStr(Format(TxtDataMin, "MMYY")) + Chr(13)
                    SQL = SQL + " AND " + Chr(13)
                    SQL = SQL + " Classificacao = " + MSqlStr(TblCons("Classificacao")) + Chr(13)
                    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsSdo.EOF) Then
                        SdoC = TblConsSdo("SaldoInicial")
                    Else
                        SdoC = 0
                    End If
                    Set TblConsSdo = Nothing
                    AC = TblCons("Classificacao")
               End If
               If TblCons("Classificacao") + TblCons("CCusto") <> ACC Then
                    SQL = "SELECT SaldoInicial " + Chr(13)
                    SQL = SQL + " FROM  ContPlanoSaldoCC" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    'Teste Renato Correção Saldo Inicial para Razão retroativo 09/08/2011
                    'SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                    SQL = SQL + " AND MesAno = " + MSqlStr(Format(TxtDataMin, "MMYY")) + Chr(13)
                    SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons("Classificacao")) + Chr(13)
                    SQL = SQL + " AND   CCusto = " + MSqlStr(TblCons("CCusto")) + Chr(13)
                    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsSdo.EOF) Then
                        SdoCC = TblConsSdo("SaldoInicial")
                    Else
                        SdoCC = 0
                    End If
                    Set TblConsSdo = Nothing
                    ACC = TblCons("Classificacao") + TblCons("CCusto")
               End If
               '****************************************************************************************************************************
               SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRel SET" + Chr(13)
               SQL = SQL + " VrAnterior = " + MSqlNum(SdoC) + " , " + Chr(13)
               SQL = SQL + " VrAnteriorCCusto = " + MSqlNum(SdoCC) + " , " + Chr(13)
               SdoC = SdoC - TblCons("VrDebite") + TblCons("VrCredite")
               SdoCC = SdoCC - TblCons("VrDebite") + TblCons("VrCredite")
               SQL = SQL + " VrAtual = " + MSqlNum(SdoC) + " , " + Chr(13)
               SQL = SQL + " VrAtualCCusto = " + MSqlNum(SdoCC) + Chr(13)
               SQL = SQL + " WHERE ROWID = " + MSqlStr(TblCons("ROWID"))
               AbreTabela.SqlSELECT (SQL)
               '****************************************************************************************************************************
               TblCons.MoveNext
          Wend
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '******************** PRESERVA NA TABELA SOMENTE PERIODO SELECIONADO COM COMPOSIÇÃO DE SALDO ********************************
    '****************************************************************************************************************************
    SQL = " DELETE " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " WHERE Data NOT BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    SQL = SQL + " OR    Registro =" + MSqlStr("0000000000")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT a.Classificacao " + Chr(13)
    SQL = SQL + "      , b.VrAnterior" + Chr(13)
    SQL = SQL + "      , c.VrAtual" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "    (SELECT cr.Registro" + Chr(13)
    SQL = SQL + "          , cr.Classificacao" + Chr(13)
    SQL = SQL + "          , cr.Data" + Chr(13)
    SQL = SQL + "          , cr.VrAnterior" + Chr(13)
    SQL = SQL + "          , cr.VrAtual" + Chr(13)
    SQL = SQL + "          , (ROW_NUMBER() OVER (PARTITION BY cr.Classificacao ORDER BY cr.Data, cr.Registro)) as Sequencia" + Chr(13)
    SQL = SQL + "       FROM ContRazaoRel cr) B" + Chr(13)
    SQL = SQL + "   , (SELECT cr.Registro" + Chr(13)
    SQL = SQL + "           , cr.Classificacao" + Chr(13)
    SQL = SQL + "           , cr.Data" + Chr(13)
    SQL = SQL + "           , cr.VrAnterior" + Chr(13)
    SQL = SQL + "           , cr.VrAtual" + Chr(13)
    SQL = SQL + "           , (ROW_NUMBER() OVER (PARTITION BY cr.Classificacao ORDER BY cr.Data, cr.Registro)) as Sequencia" + Chr(13)
    SQL = SQL + "       FROM ContRazaoRel cr) C" + Chr(13)
    SQL = SQL + "   , (SELECT cr.Classificacao" + Chr(13)
    SQL = SQL + "           , MIN(cr.Sequencia) Minseq" + Chr(13)
    SQL = SQL + "           , MAX(cr.Sequencia) Maxseq" + Chr(13)
    SQL = SQL + "        FROM (SELECT cr.Registro" + Chr(13)
    SQL = SQL + "                   , cr.Classificacao" + Chr(13)
    SQL = SQL + "                   , cr.Data" + Chr(13)
    SQL = SQL + "                   , cr.VrAnterior" + Chr(13)
    SQL = SQL + "                   , cr.VrAtual" + Chr(13)
    SQL = SQL + "                   , (ROW_NUMBER() OVER (PARTITION BY cr.Classificacao ORDER BY cr.Data, cr.Registro)) as Sequencia" + Chr(13)
    SQL = SQL + "                FROM ContRazaoRel  cr) cr" + Chr(13)
    SQL = SQL + "                GROUP BY cr.Classificacao) A" + Chr(13)
    SQL = SQL + " WHERE A.Classificacao = B.Classificacao" + Chr(13)
    SQL = SQL + "   AND a.Minseq        = b.Sequencia" + Chr(13)
    SQL = SQL + "   AND a.Classificacao = c.Classificacao" + Chr(13)
    SQL = SQL + "   AND a.Maxseq        = c.Sequencia" + Chr(13)
    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsSdo.EOF) Then
        TblConsSdo.MoveFirst
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET" + Chr(13)
        SQL = SQL + " VrAnterior = " + MSqlNum(TblConsSdo("VrAnterior")) + " , " + Chr(13)
        SQL = SQL + " VrAtual = " + MSqlNum(TblConsSdo("VrAtual")) + Chr(13)
        SQL = SQL + " WHERE Classificacao = " + MSqlStr(TblConsSdo("Classificacao"))
        AbreTabela.SqlSELECT (SQL)
        TblConsSdo.MoveNext
    End If
    Set TblConsSdo = Nothing
    '****************************************************************************************************************************
    '****************** PRESERVA NA TABELA SOMENTE PERIODO SELECIONADO COM COMPOSIÇÃO DE SALDO **********************************
    '****************************************************************************************************************************
    SQL = " DELETE " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " WHERE Data NOT BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
    SQL = SQL + " OR    Registro =" + MSqlStr("0000000000")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkSemMovZer.Value = 0 Then
        SQL = " DELETE " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
        SQL = SQL + " WHERE ABS(VrAnterior) + ABS(VrDebite) + ABS(VrCredite) + ABS(VrAtual) = 0" + Chr(13)
        SQL = SQL + " AND   LENGTH(Classificacao) = 13" + Chr(13)
        SQL = SQL + " AND   Classificacao IN (SELECT Classificacao FROM ContPlanoSaldo" + Chr(13)
        SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                         AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + "                         AND   ABS(SaldoInicial) + ABS(Debito) + ABS(Credito) + ABS(SaldoFinal) = 0" + Chr(13)
        SQL = SQL + "                        )"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Me.Caption = Titulo + "   GERANDO O RELATÓRIO ..."
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    If ChkMatricial.Value = 0 Then
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
        Imprimir.WindowTitle = Titulo
        Screen.MousePointer = 0
        Me.Caption = Titulo
        Imprimir.Action = 1
    Else
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        ImprimirTxt.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
        ImprimirTxt.PrintFileName = "C:\Linner\Video"
        ImprimirTxt.Destination = crptToFile
        Screen.MousePointer = 0
        Me.Caption = Titulo
        ImprimirTxt.Action = 0
        FrmReadMe.Show
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub TxtDataMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMin) <> 0 Then
        TxtDataMin = MFormat(TxtDataMin, "##/##/####")
        ListaCCusto.Clear
        ListaCCustoSelecionado.Clear
        ListaLote.Clear
        ListaLoteSelecionado.Clear
    End If
    TxtDataMin.BackColor = &H80000005
End Sub
Private Sub TxtDataMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMax) <> 0 Then
        TxtDataMax = MFormat(TxtDataMax, "##/##/####")
        ListaCCusto.Clear
        ListaCCustoSelecionado.Clear
        ListaLote.Clear
        ListaLoteSelecionado.Clear
    End If
    TxtDataMax.BackColor = &H80000005
End Sub
Private Sub TxtContaMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaMin.SelStart = 0
    TxtContaMin.SelLength = Len(TxtContaMin)
    TxtContaMin.BackColor = &H80000016
End Sub
Private Sub TxtContaMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaMin = ""
        FocoPoint = True
        Set Foco = Me.TxtContaMin
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContaMin_LostFocus()
    MensStatusBar ""
    If Len(TxtContaMin) <> 0 Then
        If Len(TxtContaMin) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtContaMin, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtContaMin = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtContaMin: Mascara: TxtContaMin = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
        If MVal(TxtContaMin) < 999999 Then
           TxtContaMin = Left(CStr(MVal(TxtContaMin)) + "0000000000000", 13)
        End If
        TxtDataMax = MFormat(TxtDataMax, "##/##/####")
        ListaCCusto.Clear
        ListaCCustoSelecionado.Clear
        ListaLote.Clear
        ListaLoteSelecionado.Clear
    End If
    TxtContaMin.BackColor = &H80000005
End Sub
Private Sub TxtContaMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaMax.SelStart = 0
    TxtContaMax.SelLength = Len(TxtContaMax)
    TxtContaMax.BackColor = &H80000016
End Sub
Private Sub TxtContaMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaMax = ""
        FocoPoint = True
        Set Foco = Me.TxtContaMax
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContaMax_LostFocus()
    MensStatusBar ""
    If Len(TxtContaMax) <> 0 Then
        If Len(TxtContaMax) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtContaMax, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtContaMax = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtContaMax: Mascara: TxtContaMax = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
        If MVal(TxtContaMax) < 999999 Then
           TxtContaMax = Left(CStr(MVal(TxtContaMax)) + "9999999999999", 13)
        End If
        TxtDataMax = MFormat(TxtDataMax, "##/##/####")
        ListaCCusto.Clear
        ListaCCustoSelecionado.Clear
        ListaLote.Clear
        ListaLoteSelecionado.Clear
    End If
    TxtContaMax.BackColor = &H80000005
End Sub
Private Sub CmdOK_Click()
    CarregaCCusto
    CarregaLote
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
