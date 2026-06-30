VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelDiversosEntrada 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios Diversos de Livros Fiscais de Entradas"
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
   Icon            =   "FrmLivRelDiversosEntrada.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   50
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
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
      Begin VB.TextBox TxtUltPagina 
         Alignment       =   1  'Right Justify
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
         Left            =   4665
         MaxLength       =   10
         TabIndex        =   39
         Top             =   4350
         Width           =   1200
      End
      Begin VB.Frame Frame1 
         Height          =   6300
         Left            =   0
         TabIndex        =   21
         Top             =   20
         Width           =   2145
         Begin VB.PictureBox CmdTodosCfop 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   720
            Picture         =   "FrmLivRelDiversosEntrada.frx":030A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   9
            ToolTipText     =   "Selecionar Todos"
            Top             =   4230
            Width           =   300
         End
         Begin VB.PictureBox CmdNenhumCfop 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   1020
            Picture         =   "FrmLivRelDiversosEntrada.frx":04D4
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   10
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   4230
            Width           =   300
         End
         Begin VB.PictureBox CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   720
            Picture         =   "FrmLivRelDiversosEntrada.frx":069E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   3
            ToolTipText     =   "Selecionar Todos"
            Top             =   1280
            Width           =   300
         End
         Begin VB.PictureBox CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   1020
            Picture         =   "FrmLivRelDiversosEntrada.frx":0868
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   4
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   1280
            Width           =   300
         End
         Begin VB.ListBox ListaCfopSelecionado 
            BackColor       =   &H80000018&
            Height          =   1320
            Left            =   30
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   4875
            Width           =   2050
         End
         Begin VB.ListBox ListaCfop 
            BackColor       =   &H80000018&
            Height          =   1320
            Left            =   60
            Sorted          =   -1  'True
            TabIndex        =   8
            Top             =   2865
            Width           =   2050
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H80000018&
            Height          =   690
            Left            =   45
            Sorted          =   -1  'True
            TabIndex        =   6
            Top             =   1860
            Width           =   2055
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            Height          =   900
            Left            =   30
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   2055
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   30
            TabIndex        =   11
            Top             =   4590
            Width           =   2055
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "CFOP"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   60
            TabIndex        =   7
            Top             =   2610
            Width           =   2055
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   30
            TabIndex        =   5
            Top             =   1620
            Width           =   2055
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   30
            TabIndex        =   1
            Top             =   150
            Width           =   2055
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6300
         Left            =   6650
         TabIndex        =   22
         Top             =   30
         Width           =   4815
         _Version        =   65536
         _ExtentX        =   8493
         _ExtentY        =   11112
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
         Begin VB.PictureBox CmdTodosFornecedores 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2070
            Picture         =   "FrmLivRelDiversosEntrada.frx":0A32
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   43
            ToolTipText     =   "Selecionar Todos"
            Top             =   4590
            Width           =   300
         End
         Begin VB.PictureBox CmdNenhumFornecedor 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2370
            Picture         =   "FrmLivRelDiversosEntrada.frx":0BFC
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   44
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   4590
            Width           =   300
         End
         Begin VB.PictureBox CmdTodosTipoMovimento 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2250
            Picture         =   "FrmLivRelDiversosEntrada.frx":0DC6
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   31
            ToolTipText     =   "Selecionar Todos"
            Top             =   1670
            Width           =   300
         End
         Begin VB.PictureBox CmdNenhumTipoMovimento 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2250
            Picture         =   "FrmLivRelDiversosEntrada.frx":0F90
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   32
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   1970
            Width           =   300
         End
         Begin VB.PictureBox CmdTodosEspecie 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2250
            Picture         =   "FrmLivRelDiversosEntrada.frx":115A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   25
            ToolTipText     =   "Selecionar Todos"
            Top             =   480
            Width           =   300
         End
         Begin VB.PictureBox CmdNenhumEspecie 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2250
            Picture         =   "FrmLivRelDiversosEntrada.frx":1324
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   26
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   780
            Width           =   300
         End
         Begin VB.ListBox ListaEspecie 
            BackColor       =   &H80000018&
            Height          =   900
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   24
            Top             =   300
            Width           =   2050
         End
         Begin VB.ListBox ListaEspecieSelecionado 
            BackColor       =   &H80000018&
            Height          =   900
            Left            =   2610
            Sorted          =   -1  'True
            TabIndex        =   28
            Top             =   300
            Width           =   2050
         End
         Begin VB.ListBox ListaTipoMovimentoSelecionado 
            BackColor       =   &H80000018&
            Height          =   1110
            Left            =   2610
            Sorted          =   -1  'True
            TabIndex        =   34
            Top             =   1590
            Width           =   2050
         End
         Begin VB.ListBox ListaTipoMovimento 
            BackColor       =   &H80000018&
            Height          =   1110
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   30
            Top             =   1590
            Width           =   2050
         End
         Begin VB.ListBox ListaFornecedorSelecionado 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1050
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   38
            Top             =   5160
            Width           =   4500
         End
         Begin VB.ListBox ListaFornecedor 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1380
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   36
            Top             =   3000
            Width           =   4500
         End
         Begin VB.Label Label14 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "ESPÉCIES DE DOCS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   23
            Top             =   100
            Width           =   2055
         End
         Begin VB.Label Label13 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2610
            TabIndex        =   27
            Top             =   100
            Width           =   2055
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2610
            TabIndex        =   33
            Top             =   1350
            Width           =   2055
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "TIPO MOVIMENTO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   29
            Top             =   1350
            Width           =   2055
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "FORNECEDORES "
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   35
            Top             =   2800
            Width           =   4500
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   37
            Top             =   4920
            Width           =   4500
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   6540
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
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   450
         Left            =   5050
         TabIndex        =   20
         ToolTipText     =   "Sair"
         Top             =   5700
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelDiversosEntrada.frx":14EE
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   450
         Left            =   3650
         TabIndex        =   19
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5700
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelDiversosEntrada.frx":1808
      End
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   2200
         TabIndex        =   13
         Top             =   4980
         Width           =   4350
         _Version        =   65536
         _ExtentX        =   7673
         _ExtentY        =   1058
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
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   15
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   17
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   210
            Left            =   240
            TabIndex        =   14
            Top             =   210
            Width           =   675
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   16
            Top             =   195
            Width           =   120
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   2250
         Top             =   4680
         Visible         =   0   'False
         Width           =   4250
         _ExtentX        =   7488
         _ExtentY        =   503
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
         FillColor       =   192
         Picture         =   "FrmLivRelDiversosEntrada.frx":1B22
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   450
         Left            =   2250
         TabIndex        =   18
         ToolTipText     =   "Filtrar Dados"
         Top             =   5700
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelDiversosEntrada.frx":1B3E
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   4150
         Left            =   2250
         TabIndex        =   40
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4305
         _Version        =   65536
         _ExtentX        =   7594
         _ExtentY        =   7320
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
            BackColor       =   &H80000018&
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
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   41
            Top             =   360
            Width           =   4035
         End
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2865
         TabIndex        =   42
         Top             =   4350
         Width           =   1350
      End
   End
End
Attribute VB_Name = "FrmLivRelDiversosEntrada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Codigo As String
Dim Lista As String
Dim RedutorIni As String
Dim RedutorFim As String
Dim RelRpt(26) As String
Dim RelTitulo(26) As String
Dim Opcao As Integer
Dim Empresa As String
Private Sub Form_Load()
    '****************************************************************************************************************************
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    TxtDatMin = MascRet
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    '****************************************************************************************************************************
    Relatorios
    Me.Show
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    ListaCfop.Clear
    ListaCfopSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If TblCons("Codigo") = TblWorkEmp("Empresa") Then
            ListaEmpresaSelecionado.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        Else
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCfop WHERE Codigo BETWEEN  " + MSqlStr("1000") + " AND " + MSqlStr("5000") + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaCfop.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Empresa = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + DbaRel + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivPagina"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivPagina (Empresa VARCHAR2(2) ,Pagina NUMBER(3))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To 99
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_LivPagina VALUES(" + MSqlStr(MFormat(A, "##")) + "," + MSqlNum("0") + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    TxtUltPagina = "1"
    '****************************************************************************************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, MLeftSt("Titulo                                  ", 40) + "NomedoRpt"
    Print #1, MLeftSt("Consistência                            ", 40) + "LivConsEntradaI.rpt"
    Print #1, MLeftSt("Resumo_Cfop                             ", 40) + "LivResCfopEntradasVII.rpt"
    Print #1, MLeftSt("Transf.Entradas                         ", 40) + "LivEntradaTrans.rpt"
    Print #1, MLeftSt("Resumo_Aliq/Cfop                        ", 40) + "LivResAliqEntradasV.rpt"
   'Print #1, MLeftSt("G.I.A.                                  ", 40) + "LivResinfgiEntradasIII.rpt
   'Print #1, MLeftSt("Rel.Cfop/Decreto                        ", 40) + "LivResCfopEntradasVi.rpt
   'Print #1, MLeftSt("Rel.Cfop/Tipo                           ", 40) + "LivResCfopEntradasIV.rpt
   'Print #1, MLeftSt("Resumo_Entrada                          ", 40) + "LivEntradaResII.rpt
    Close #1
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If InStr(Rpt, UCase("LivEntrada?")) <> 0 Or (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo + "         " + ListaRelatorio.List(ListaRelatorio.ListIndex)
    TxtUltPagina = "1"
    '****************************************************************************************************************************
    SQL = "UPDATE  " + "T" + UsuarioCodigo + "_LivPagina  SET Pagina = " + MSqlStr("0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpOK_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    If ListaFornecedorSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos um Fornecedor"), vbCritical, "Atenção   !!!"
        ListaFornecedor.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos ..."
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA VARCHAR2(2),"
    SQL = SQL + " PERIODO VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + ","
        SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivEntradaRel"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    Set FormName = Me
    '****************************************************************************************************************************
    Criar_LivEntradaRel
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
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
    If UCase(Rpt) = UCase("LivEntradaTrans.rpt") Then
        '************************************************************************************************************************
        Sql_LivEntradaTrans
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivConsEntradaI.rpt") Then
        '************************************************************************************************************************
        Sql_LivConsEntradaI
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivResCfopEntradasV.rpt") Then
        '************************************************************************************************************************
        Sql_LivResCfopEntradasV
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivResCfopEntradasVII.rpt") Then
        '************************************************************************************************************************
        Sql_LivResCfopEntradasVII
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
        '************************************************************************************************************************
        RptSub = "LivEntradaUf.rpt"
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivConsEntradaUf.rpt") Then Sql_LivResCfopEntradasVII_LivEntradaUf
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Sql_LivEntradaTrans()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.FantASIa," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   CadFornecedor.CnpjCpf = CadEmpresa.Cnpj" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Fornecedor ASC," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro ASC," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto ASC" + Chr(13)
End Sub
Private Sub Sql_LivConsEntradaI()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.TipoMovimento," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.TipoTributAcaoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.RegFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa ASC" + Chr(13)
End Sub
Private Sub Sql_LivResCfopEntradasVII()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     LivCfop.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".LivCfop LivCfop," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Cfop = LivCfop.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivCfop.Codigo ASC," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto ASC" + Chr(13)
End Sub
Private Sub Sql_LivResCfopEntradasVII_LivEntradaUf()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.OutrasIcms" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf ASC" + Chr(13)
End Sub
Private Sub Sql_LivResCfopEntradasV()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivCfop.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".LivCfop LivCfop," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Cfop = LivCfop.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms ASC," + Chr(13)
    SQL = SQL + "     LivCfop.Codigo ASC" + Chr(13)
End Sub
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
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
Private Sub TxtDatMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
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
Private Sub TxtDatMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
End Sub
Private Sub CmdFiltrar_Click()
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSaldoApuRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaldoApuRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApu WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    If ListaCfopSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos um Cfop"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    '****************************************************************************************************************************
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    '****************************************************************************************************************************
    If TxtDatMin = "" Or TxtDatMax = "" Then
        MsgBox "Verifique datas sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtDatMin.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set FormName = Me
    '****************************************************************************************************************************
    SQL = "DELETE LivEntradaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Filtrar_LivEntradaRel
    '****************************************************************************************************************************
    CarregaEspecie
End Sub
Private Sub CarregaEspecie()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    '****************************************************************************************************************************
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    '****************************************************************************************************************************
    If ListaCfopSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT Especie FROM LivEntradaTmp"
    SQL = SQL + " WHERE ("
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " Cfop = " + MSqlStr(Left(ListaCfopSelecionado.List(A), 4))
    Next A
    SQL = SQL + " ) "
    SQL = SQL + " GROUP BY Especie"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Nome FROM CobDocTipo"
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo  = " + MSqlStr(TblCons("Especie"))
            Set TblConsDep = AbreTabela.SqlSELECT(SQL)
            ListaEspecie.AddItem (TblCons("Especie") + "-" + TblConsDep("Nome"))
            Set TblConsDep = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub CarregaTipoMovimento()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    '****************************************************************************************************************************
    If ListaEspecieSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT TipoMovimento FROM LivEntradaTmp"
    SQL = SQL + " WHERE "
    '****************************************************************************************************************************
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " Cfop = " + MSqlStr(Left(ListaCfopSelecionado.List(A), 4))
    Next A
    SQL = SQL + " AND ( "
    '****************************************************************************************************************************
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " Especie = " + MSqlStr(Left(ListaEspecieSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) "
    '****************************************************************************************************************************
    SQL = SQL + " GROUP BY TipoMovimento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Nome FROM CadTipoMovimento "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + MSqlStr(TblCons("TipoMovimento"))
            Set TblConsTipMov = AbreTabela.SqlSELECT(SQL)
            ListaTipoMovimento.AddItem (TblCons("TipoMovimento") + "-" + TblConsTipMov("Nome"))
            Set TblConsTipMov = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub CarregaFornecedor()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    '****************************************************************************************************************************
    If ListaTipoMovimentoSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT Fornecedor FROM LivEntradaTmp " + Chr(13)
    SQL = SQL + " WHERE (" + Chr(13)
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " Cfop = " + MSqlStr(Left(ListaCfopSelecionado.List(A), 4)) + Chr(13)
    Next A
    SQL = SQL + " ) AND ("
    '****************************************************************************************************************************
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " Especie = " + MSqlStr(Left(ListaEspecieSelecionado.List(A), 2)) + Chr(13)
    Next A
    SQL = SQL + " ) AND ("
    '****************************************************************************************************************************
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " TipoMovimento = " + MSqlStr(Left(ListaTipoMovimentoSelecionado.List(A), 3)) + Chr(13)
    Next A
    '****************************************************************************************************************************
    SQL = SQL + " ) " + Chr(13)
    SQL = SQL + " GROUP BY Fornecedor" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Nome FROM CadFornecedor "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + MSqlStr(TblCons("Fornecedor"))
            Set TblConsFor = AbreTabela.SqlSELECT(SQL)
            ListaFornecedor.AddItem (Left(TblConsFor("Nome") + Space(31), 31) + " " + TblCons("Fornecedor"))
            Set TblConsFor = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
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
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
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
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaCfop_DblClick()
    Lista = ListaCfop
    If Lista = "" Then Exit Sub
    ListaCfopSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaCfop.ListCount - 1
        If ListaCfop.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaCfop.List(A)
        End If
    Next A
    ListaCfop.Clear
    For A = 1 To AA
        ListaCfop.AddItem (Cpo(A))
    Next A
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    ListaCfop.SetFocus
End Sub
Private Sub ListaCfopSelecionado_DblClick()
    Lista = ListaCfopSelecionado
    If Lista = "" Then Exit Sub
    ListaCfop.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If ListaCfopSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaCfopSelecionado.List(A)
        End If
    Next A
    ListaCfopSelecionado.Clear
    For A = 1 To AA
        ListaCfopSelecionado.AddItem (Cpo(A))
    Next A
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    ListaCfopSelecionado.SetFocus
End Sub
Private Sub CmdTodosCfop_Click()
    For A = 0 To ListaCfop.ListCount - 1
        ListaCfopSelecionado.AddItem (ListaCfop.List(A))
    Next A
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    ListaCfop.Clear
    ListaCfopSelecionado.SetFocus
End Sub
Private Sub CmdNenhumCfop_Click()
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        ListaCfop.AddItem (ListaCfopSelecionado.List(A))
    Next A
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    ListaCfopSelecionado.Clear
    ListaCfop.SetFocus
End Sub
Private Sub ListaEspecie_DblClick()
    Lista = ListaEspecie
    If Lista = "" Then Exit Sub
    ListaEspecieSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEspecie.ListCount - 1
        If ListaEspecie.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEspecie.List(A)
        End If
    Next A
    ListaEspecie.Clear
    For A = 1 To AA
        ListaEspecie.AddItem (Cpo(A))
    Next A
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    CarregaTipoMovimento
    ListaEspecie.SetFocus
End Sub
Private Sub ListaEspecieSelecionado_DblClick()
    Lista = ListaEspecieSelecionado
    If Lista = "" Then Exit Sub
    ListaEspecie.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        If ListaEspecieSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEspecieSelecionado.List(A)
        End If
    Next A
    ListaEspecieSelecionado.Clear
    For A = 1 To AA
        ListaEspecieSelecionado.AddItem (Cpo(A))
    Next A
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    CarregaTipoMovimento
    ListaEspecieSelecionado.SetFocus
End Sub
Private Sub CmdTodosEspecie_Click()
    For A = 0 To ListaEspecie.ListCount - 1
        ListaEspecieSelecionado.AddItem (ListaEspecie.List(A))
    Next A
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    ListaEspecie.Clear
    CarregaTipoMovimento
    ListaEspecieSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEspecie_Click()
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        ListaEspecie.AddItem (ListaEspecieSelecionado.List(A))
    Next A
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    ListaEspecieSelecionado.Clear
    CarregaTipoMovimento
    ListaEspecie.SetFocus
End Sub
Private Sub ListaTipoMovimento_DblClick()
    Lista = ListaTipoMovimento
    If Lista = "" Then Exit Sub
    ListaTipoMovimentoSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaTipoMovimento.ListCount - 1
        If ListaTipoMovimento.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaTipoMovimento.List(A)
        End If
    Next A
    ListaTipoMovimento.Clear
    For A = 1 To AA
        ListaTipoMovimento.AddItem (Cpo(A))
    Next A
    CarregaFornecedor
    ListaTipoMovimento.SetFocus
End Sub
Private Sub ListaTipoMovimentoSelecionado_DblClick()
    Lista = ListaTipoMovimentoSelecionado
    If Lista = "" Then Exit Sub
    ListaTipoMovimento.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        If ListaTipoMovimentoSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaTipoMovimentoSelecionado.List(A)
        End If
    Next A
    ListaTipoMovimentoSelecionado.Clear
    For A = 1 To AA
        ListaTipoMovimentoSelecionado.AddItem (Cpo(A))
    Next A
    CarregaFornecedor
    ListaTipoMovimentoSelecionado.SetFocus
End Sub
Private Sub ListaFornecedor_DblClick()
    Lista = ListaFornecedor
    If Lista = "" Then Exit Sub
    ListaFornecedorSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaFornecedor.ListCount - 1
        If ListaFornecedor.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaFornecedor.List(A)
        End If
    Next A
    ListaFornecedor.Clear
    For A = 1 To AA
        ListaFornecedor.AddItem (Cpo(A))
    Next A
    ListaFornecedor.SetFocus
End Sub
Private Sub ListaFornecedorSelecionado_DblClick()
    Lista = ListaFornecedorSelecionado
    If Lista = "" Then Exit Sub
    ListaFornecedor.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaFornecedorSelecionado.ListCount - 1
        If ListaFornecedorSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaFornecedorSelecionado.List(A)
        End If
    Next A
    ListaFornecedorSelecionado.Clear
    For A = 1 To AA
        ListaFornecedorSelecionado.AddItem (Cpo(A))
    Next A
    ListaFornecedorSelecionado.SetFocus
End Sub
Private Sub CmdTodosTipoMovimento_Click()
    For A = 0 To ListaTipoMovimento.ListCount - 1
        ListaTipoMovimentoSelecionado.AddItem (ListaTipoMovimento.List(A))
    Next A
    ListaTipoMovimento.Clear
    CarregaFornecedor
    ListaTipoMovimentoSelecionado.SetFocus
End Sub
Private Sub CmdNenhumTipoMovimento_Click()
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        ListaTipoMovimento.AddItem (ListaTipoMovimentoSelecionado.List(A))
    Next A
    ListaTipoMovimentoSelecionado.Clear
    CarregaFornecedor
    ListaTipoMovimento.SetFocus
End Sub
Private Sub CmdTodosFornecedores_Click()
    For A = 0 To ListaFornecedor.ListCount - 1
        ListaFornecedorSelecionado.AddItem (ListaFornecedor.List(A))
    Next A
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.SetFocus
End Sub
Private Sub CmdNenhumFornecedor_Click()
    For A = 0 To ListaFornecedorSelecionado.ListCount - 1
        ListaFornecedor.AddItem (ListaFornecedorSelecionado.List(A))
    Next A
    ListaFornecedorSelecionado.Clear
    ListaFornecedor.SetFocus
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub TxtUltPagina_GotFocus()
    TxtUltPagina.SelStart = 0
    TxtUltPagina.SelLength = Len(TxtUltPagina)
End Sub
Private Sub TxtUltPagina_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltPagina_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtUltPagina_LostFocus()
    '****************************************************************************************************************************
    SQL = "UPDATE  " + "T" + UsuarioCodigo + "_LivPagina  SET Pagina = " + MSqlStr(CStr(TxtUltPagina - 1))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
