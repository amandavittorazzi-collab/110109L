VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContLancamentoRel 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Lançamentos Contábeis"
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
   Icon            =   "FrmContLancamentoRel.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   5700
      Top             =   5520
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
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   6500
         Picture         =   "FrmContLancamentoRel.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   5200
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   900
         Left            =   800
         Picture         =   "FrmContLancamentoRel.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   5200
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4980
         Left            =   690
         TabIndex        =   1
         Top             =   150
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   8784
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
            Left            =   4800
            Sorted          =   -1  'True
            TabIndex        =   31
            Top             =   2055
            Width           =   2280
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            Height          =   900
            Left            =   7515
            Sorted          =   -1  'True
            TabIndex        =   30
            Top             =   2040
            Width           =   2280
         End
         Begin VB.PictureBox CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   7155
            Picture         =   "FrmContLancamentoRel.frx":149E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   29
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   2400
            Width           =   300
         End
         Begin VB.PictureBox CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   7155
            Picture         =   "FrmContLancamentoRel.frx":1668
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   28
            ToolTipText     =   "Selecionar Todos"
            Top             =   2100
            Width           =   300
         End
         Begin VB.CheckBox ChkTodas 
            Caption         =   "SAIR TODAS AS CONTAS INCLUSIVE AS SEM MOVIMENTOS"
            Height          =   225
            Left            =   4770
            TabIndex        =   27
            Top             =   3090
            Width           =   4935
         End
         Begin VB.OptionButton OptDc 
            Caption         =   "Ambos"
            Height          =   228
            Index           =   2
            Left            =   5350
            TabIndex        =   26
            Top             =   1035
            Value           =   -1  'True
            Width           =   1596
         End
         Begin VB.OptionButton OptDc 
            Caption         =   "Credite"
            Height          =   228
            Index           =   1
            Left            =   5350
            TabIndex        =   25
            Top             =   780
            Width           =   1596
         End
         Begin VB.OptionButton OptDc 
            Caption         =   "Debite"
            Height          =   228
            Index           =   0
            Left            =   5350
            TabIndex        =   24
            Top             =   525
            Width           =   1596
         End
         Begin VB.Frame Frame1 
            Height          =   1485
            Left            =   4750
            TabIndex        =   5
            Top             =   3300
            Width           =   5100
            Begin VB.TextBox TxtContaMax 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   13
               TabIndex        =   20
               Top             =   1100
               Width           =   1700
            End
            Begin VB.TextBox TxtContaMin 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   13
               TabIndex        =   18
               Top             =   1100
               Width           =   1700
            End
            Begin VB.TextBox TxtLoteMax 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   6
               TabIndex        =   16
               Top             =   800
               Width           =   1700
            End
            Begin VB.TextBox TxtLoteMin 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   6
               TabIndex        =   14
               Top             =   800
               Width           =   1700
            End
            Begin VB.TextBox TxtRegistroMax 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   10
               TabIndex        =   8
               Top             =   200
               Width           =   1700
            End
            Begin VB.TextBox TxtRegistroMin 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   10
               TabIndex        =   6
               Top             =   200
               Width           =   1700
            End
            Begin VB.TextBox TxtDataMax 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   10
               TabIndex        =   12
               Top             =   500
               Width           =   1700
            End
            Begin VB.TextBox TxtDataMin 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   10
               TabIndex        =   10
               Top             =   500
               Width           =   1700
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2950
               TabIndex        =   19
               Top             =   1095
               Width           =   120
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Classific:"
               Height          =   210
               Left            =   200
               TabIndex        =   17
               Top             =   1095
               Width           =   660
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2950
               TabIndex        =   15
               Top             =   795
               Width           =   120
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "Lote :"
               Height          =   210
               Left            =   200
               TabIndex        =   13
               Top             =   795
               Width           =   405
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2950
               TabIndex        =   7
               Top             =   195
               Width           =   120
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "Registro :"
               Height          =   210
               Left            =   200
               TabIndex        =   23
               Top             =   195
               Width           =   690
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2950
               TabIndex        =   11
               Top             =   495
               Width           =   120
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Data :"
               Height          =   210
               Left            =   200
               TabIndex        =   9
               Top             =   495
               Width           =   420
            End
         End
         Begin Threed.SSFrame FraRelatorio 
            Height          =   4095
            Left            =   150
            TabIndex        =   2
            ToolTipText     =   "Duplo click para trocar nomes"
            Top             =   240
            Width           =   4395
            _Version        =   65536
            _ExtentX        =   7752
            _ExtentY        =   7223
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
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   2760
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
               TabIndex        =   4
               Top             =   3660
               Width           =   4095
            End
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS Origem "
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   4800
            TabIndex        =   33
            Top             =   1800
            Width           =   2265
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   7515
            TabIndex        =   32
            Top             =   1800
            Width           =   2265
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   1440
            Left            =   8280
            Picture         =   "FrmContLancamentoRel.frx":1832
            Top             =   210
            Width           =   1485
         End
      End
   End
End
Attribute VB_Name = "FrmContLancamentoRel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RelTitulo(12) As String
Dim RelRpt(12) As String
Dim Titulo As String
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
    Relatorios
    Me.Show
    DoEvents
    '**************** Empresa Origem Dos Lançamentos*****************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <='50'" + Chr(13)
    SQL = SQL + "   AND Codigo <> '00'" + Chr(13)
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
    TxtLivro = "1"
    TxtFolha = "2"
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    '****************************************************************************************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, MLeftSt("Titulo                                  ", 40) + "NomedoRpt"
    Print #1, MLeftSt("Geral (Lancamento+Vinculo+CCusto)       ", 40) + "ContLancamentoRel.rpt"
    Print #1, MLeftSt("Data                                    ", 40) + "ContLancamentoData.rpt"
    Print #1, MLeftSt("CCusto                                  ", 40) + "ContLancamentoCcusto.rpt"
    Print #1, MLeftSt("Vinculo                                 ", 40) + "ContLancamentoVinculo.rpt"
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
'********************************************************************************************************************************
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
Private Sub Filtrar()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    On Error Resume Next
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
    MascTip = "##/##/####": MascCpo = DataIni: Mascara: DataMinSql = MascRetSql
    MascTip = "##/##/####": MascCpo = DataFin: Mascara: DataMaxSql = MascRetSql
    '****************************************************************************************************************************
    SQL = "SELECT MIN(Registro) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegistroMin = IIf(IsNull(TblCons(0)), 0, TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegistroMax = IIf(IsNull(TblCons(0)), 0, TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT MIN(Lote) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtLoteMin = IIf(IsNull(TblCons(0)), 0, TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Lote) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtLoteMax = IIf(IsNull(TblCons(0)), 0, TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT MIN(Classificacao) FROM ( " + Chr(13)
    SQL = SQL + " SELECT MIN(ContPlano.Classificacao) AS Classificacao FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Debite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Classificacao >= " + AspTip + "0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Elementar >= " + MSqlStr("E") + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "ContLancamento.Origem") + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT MIN(ContPlano.Classificacao) AS Classificacao   FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Credite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Classificacao >= " + AspTip + "0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "ContLancamento.Origem") + Chr(13)
    SQL = SQL + " ) A"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtContaMin = MNull(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Max(Classificacao) FROM (" + Chr(13)
    SQL = SQL + " SELECT Max(ContPlano.Classificacao) AS Classificacao FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Debite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Classificacao >= " + AspTip + "0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Elementar >= " + MSqlStr("E") + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "ContLancamento.Origem") + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT Max(ContPlano.Classificacao) AS Classificacao  FROM  ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Credite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Classificacao >= " + AspTip + "0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "ContLancamento.Origem") + Chr(13)
    SQL = SQL + " )  A"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtContaMax = MNull(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdOK_Click()
    If ListaRelatorio.ListIndex < 0 Then
        Me.Hide
        Msg = MsgBox("Selecione um Relatorio", vbExclamation, "Atenção!")
        Me.Show
        DoEvents
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then ListaEmpresa.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If TxtRegistroMin = "" Then TxtRegistroMin.SetFocus: Exit Sub
    If TxtRegistroMax = "" Then TxtRegistroMax.SetFocus: Exit Sub
    If TxtDataMin = "" Then TxtDataMin.SetFocus: Exit Sub
    If TxtDataMax = "" Then TxtDataMax.SetFocus: Exit Sub
    If TxtLoteMin = "" Then TxtLoteMin.SetFocus: Exit Sub
    If TxtLoteMax = "" Then TxtLoteMax.SetFocus: Exit Sub
    If TxtContaMin = "" Then TxtContaMin.SetFocus: Exit Sub
    If TxtContaMax = "" Then TxtContaMax.SetFocus: Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    If TxtLivro = "" Then TxtLivro = "1"
    If TxtFolha = "" Then TxtFolha = "2"
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela Temporária ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    If OptDc(0).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " L.Registro as Registro ," + Chr(13)
        SQL = SQL + " L.Empresa as Empresa ," + Chr(13)
        SQL = SQL + " L.Data as Data ," + Chr(13)
        SQL = SQL + " L.Lote as Lote ," + Chr(13)
        SQL = SQL + " L.Debite  AS Redutor," + Chr(13)
        SQL = SQL + " D.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Debite = '00000-0' THEN  '' ELSE D.Descricao END) AS Descricao ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Debite = '00000-0' THEN  0 ELSE L.Valor END)* -1 AS Valor," + Chr(13)
        SQL = SQL + " L.Debite  AS Debite ," + Chr(13)
        SQL = SQL + " D.Classificacao  AS ClassificacaoDebite ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Debite = '00000-0' THEN  '' ELSE D.Descricao END) AS DescricaoDebite ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Debite = '00000-0' THEN  0 ELSE L.Valor END) AS VrDebite ," + Chr(13)
        SQL = SQL + " L.Credite  AS Credite ," + Chr(13)
        SQL = SQL + " C.Classificacao  AS ClassificacaoCredite ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Credite = '00000-0' THEN  '' ELSE C.Descricao END) AS DescricaoCredite ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Credite = '00000-0' THEN  0 ELSE L.Valor END) AS VrCredite ," + Chr(13)
        SQL = SQL + " L.Historico AS Historico ," + Chr(13)
        SQL = SQL + " L.Origem AS Origem" + Chr(13)
        SQL = SQL + " FROM  ContLancamento L,ContPlano D,ContPlano C" + Chr(13)
        SQL = SQL + " WHERE L.Debite = D.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Credite = C.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = C.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Registro BETWEEN " + MSqlStr(TxtRegistroMin) + " AND " + MSqlStr(TxtRegistroMax) + Chr(13)
        SQL = SQL + " AND   L.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   L.Lote BETWEEN " + MSqlStr(TxtLoteMin) + " AND " + MSqlStr(TxtLoteMax) + Chr(13)
        SQL = SQL + " AND   D.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    End If
    If OptDc(2).Value = True Then
        SQL = SQL + " UNION ALL" + Chr(13)
    End If
    If OptDc(1).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " L.Registro as Registro ," + Chr(13)
        SQL = SQL + " L.Empresa as Empresa ," + Chr(13)
        SQL = SQL + " L.Data as Data ," + Chr(13)
        SQL = SQL + " L.Lote as Lote ," + Chr(13)
        SQL = SQL + " L.Credite  AS Redutor," + Chr(13)
        SQL = SQL + " C.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Credite = '00000-0' THEN  '' ELSE C.Descricao END) AS Descricao ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Credite = '00000-0' THEN  0 ELSE L.Valor END) AS Valor," + Chr(13)
        SQL = SQL + " L.Debite  AS Debite ," + Chr(13)
        SQL = SQL + " D.Classificacao  AS ClassificacaoDebite ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Debite = '00000-0' THEN  '' ELSE D.Descricao END) AS DescricaoDebite ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Debite = '00000-0' THEN  0 ELSE L.Valor END) AS VrDebite ," + Chr(13)
        SQL = SQL + " L.Credite  AS Credite ," + Chr(13)
        SQL = SQL + " C.Classificacao  AS ClassificacaoCredite ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Credite = '00000-0' THEN  '' ELSE C.Descricao END) AS DescricaoCredite ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Credite = '00000-0' THEN  0 ELSE L.Valor END) AS VrCredite ," + Chr(13)
        SQL = SQL + " L.Historico AS Historico ," + Chr(13)
        SQL = SQL + " L.Origem AS Origem" + Chr(13)
        SQL = SQL + " FROM  ContLancamento L,ContPlano D,ContPlano C" + Chr(13)
        SQL = SQL + " WHERE L.Debite = D.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Credite = C.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = C.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Registro BETWEEN " + MSqlStr(TxtRegistroMin) + " AND " + MSqlStr(TxtRegistroMax) + Chr(13)
        SQL = SQL + " AND   L.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   L.Lote BETWEEN " + MSqlStr(TxtLoteMin) + " AND " + MSqlStr(TxtLoteMax) + Chr(13)
        SQL = SQL + " AND   C.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (Redutor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classificacao ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ClassificacaoDebite ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (ClassificacaoDebite) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ClassificacaoCredite ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (ClassificacaoCredite) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela de Vinculos ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoVinculoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoVinculoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " *" + Chr(13)
    SQL = SQL + " FROM  ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + " WHERE (V.Registro,V.Empresa) IN (SELECT Registro,Empresa FROM " + "T" + UsuarioCodigo + "_ContLancamentoRel)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_ContLancamentoVinculoRel (Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela de C.Custos ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCustoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCustoRel" + Chr(13)
    SQL = SQL + " NOLOGGING AS" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " L.Registro AS Registro ," + Chr(13)
    SQL = SQL + " L.Empresa AS Empresa ," + Chr(13)
    SQL = SQL + " C.CCusto AS CCusto," + Chr(13)
    SQL = SQL + " C.DC AS DC," + Chr(13)
    SQL = SQL + " D.Nome   AS Nome  ," + Chr(13)
    SQL = SQL + " CASE WHEN C.Dc = 'D' THEN" + Chr(13)
    SQL = SQL + "      C.Valor" + Chr(13)
    SQL = SQL + " ELSE"
    SQL = SQL + "      0" + Chr(13)
    SQL = SQL + " END AS VrDebite," + Chr(13)
    SQL = SQL + " CASE WHEN C.Dc = 'C' THEN" + Chr(13)
    SQL = SQL + "      C.Valor" + Chr(13)
    SQL = SQL + " ELSE" + Chr(13)
    SQL = SQL + "      0" + Chr(13)
    SQL = SQL + " END AS VrCredite" + Chr(13)
    SQL = SQL + " FROM ContLancamento L,ContLancamentoCCusto C ,CadCCusto D" + Chr(13)
    SQL = SQL + " WHERE L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
    SQL = SQL + " AND   C.CCusto  = D.Codigo" + Chr(13)
    SQL = SQL + " AND  (L.Registro,L.Empresa) IN (SELECT Registro,Empresa FROM " + "T" + UsuarioCodigo + "_ContLancamentoRel)" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_ContLancamentoCCustoRel (Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela de C.Custos ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCRel" + Chr(13)
    SQL = SQL + " NOLOGGING AS" + Chr(13)
    If OptDc(0).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " L.Registro       AS Registro ," + Chr(13)
        SQL = SQL + " L.Empresa        AS Empresa ," + Chr(13)
        SQL = SQL + " L.Data           AS Data ," + Chr(13)
        SQL = SQL + " L.Lote           AS Lote," + Chr(13)
        SQL = SQL + " L.Debite         AS Partida," + Chr(13)
        SQL = SQL + " D.Classificacao  AS ClassificacaoPartida," + Chr(13)
        SQL = SQL + " D.Descricao      AS DescricaoPartida," + Chr(13)
        SQL = SQL + " L.Credite        AS CPartida," + Chr(13)
        SQL = SQL + " C.Classificacao  AS ClassificacaoCPartida," + Chr(13)
        SQL = SQL + " C.Descricao      AS DescricaoCPartida," + Chr(13)
        SQL = SQL + " L.Historico      AS Historico," + Chr(13)
        SQL = SQL + " -L.Valor         AS ValorPartida," + Chr(13)
        SQL = SQL + " L.Valor          AS ValorCPartida," + Chr(13)
        SQL = SQL + " L.TipoMovimento  AS TipoMovimento," + Chr(13)
        SQL = SQL + " V.CCusto AS CCusto," + Chr(13)
        SQL = SQL + " W.Nome AS CCustoNome," + Chr(13)
        SQL = SQL + " CASE WHEN V.DC = 'D' THEN" + Chr(13)
        SQL = SQL + "      V.Valor" + Chr(13)
        SQL = SQL + " ELSE"
        SQL = SQL + "      0" + Chr(13)
        SQL = SQL + " END AS VrDebite," + Chr(13)
        SQL = SQL + " CASE WHEN V.DC = 'C' THEN" + Chr(13)
        SQL = SQL + "      V.Valor" + Chr(13)
        SQL = SQL + " ELSE" + Chr(13)
        SQL = SQL + "      0" + Chr(13)
        SQL = SQL + " END AS VrCredite ," + Chr(13)
        SQL = SQL + " L.Origem AS Origem" + Chr(13)
        SQL = SQL + " FROM ContLancamento L,ContLancamentoCCusto V,ContPlano D,ContPlano C,CadCCusto W" + Chr(13)
        SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   L.Empresa  = V.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Debite   = D.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa  = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Credite  = C.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
        SQL = SQL + " AND   V.CCusto   = W.Codigo" + Chr(13)
        SQL = SQL + " AND  (L.Registro,L.Empresa) IN (SELECT Registro,Empresa FROM " + "T" + UsuarioCodigo + "_ContLancamentoRel)" + Chr(13)
        SQL = SQL + " AND   D.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    End If
    If OptDc(2).Value = True Then
        SQL = SQL + " UNION ALL" + Chr(13)
    End If
    If OptDc(1).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " L.Registro       AS Registro ," + Chr(13)
        SQL = SQL + " L.Empresa        AS Empresa ," + Chr(13)
        SQL = SQL + " L.Data           AS Data ," + Chr(13)
        SQL = SQL + " L.Lote           AS Lote," + Chr(13)
        SQL = SQL + " L.Credite        AS Partida," + Chr(13)
        SQL = SQL + " C.Classificacao  AS ClassificacaoPartida," + Chr(13)
        SQL = SQL + " C.Descricao      AS DescricaoPartida," + Chr(13)
        SQL = SQL + " L.Debite         AS CPartida," + Chr(13)
        SQL = SQL + " D.Classificacao  AS ClassificacaoCPartida," + Chr(13)
        SQL = SQL + " D.Descricao      AS DescricaoCPartida," + Chr(13)
        SQL = SQL + " L.Historico      AS Historico," + Chr(13)
        SQL = SQL + " L.Valor          AS ValorPartida," + Chr(13)
        SQL = SQL + " -L.Valor         AS ValorCPartida," + Chr(13)
        SQL = SQL + " L.TipoMovimento  AS TipoMovimento," + Chr(13)
        SQL = SQL + " V.CCusto AS CCusto," + Chr(13)
        SQL = SQL + " W.Nome AS CCustoNome," + Chr(13)
        SQL = SQL + " CASE WHEN V.DC = 'D' THEN" + Chr(13)
        SQL = SQL + "      V.Valor" + Chr(13)
        SQL = SQL + " ELSE"
        SQL = SQL + "      0" + Chr(13)
        SQL = SQL + " END AS VrDebite," + Chr(13)
        SQL = SQL + " CASE WHEN V.DC = 'C' THEN" + Chr(13)
        SQL = SQL + "      V.Valor" + Chr(13)
        SQL = SQL + " ELSE" + Chr(13)
        SQL = SQL + "      0" + Chr(13)
        SQL = SQL + " END AS VrCredite ," + Chr(13)
        SQL = SQL + " L.Origem AS Origem " + Chr(13)
        SQL = SQL + " FROM ContLancamento L,ContLancamentoCCusto V,ContPlano D,ContPlano C,CadCCusto W" + Chr(13)
        SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   L.Empresa  = V.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Debite   = D.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa  = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Credite  = C.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
        SQL = SQL + " AND   V.CCusto   = W.Codigo" + Chr(13)
        SQL = SQL + " AND  (L.Registro,L.Empresa) IN (SELECT Registro,Empresa FROM " + "T" + UsuarioCodigo + "_ContLancamentoRel)" + Chr(13)
        SQL = SQL + " AND   C.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContLancamentoCCRelReg ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Registro,Empresa,Partida) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContLancamentoCCRelRed ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Partida,Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContLancamentoCCRelCC  ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (CCusto,Partida,Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
        
        
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela Temporária C.Custos ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCRel" + Chr(13)
    SQL = SQL + " NOLOGGING  AS" + Chr(13)
    SQL = SQL + " SELECT Classificacao,Descricao,CCusto,CCNome,SUM(Valor) AS Total,Conta" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "(" + Chr(13)
    If OptDc(0).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " SUBSTR(D.Classificacao,1,6)||' '||(CASE WHEN L.Debite = '00000-0' THEN  '' ELSE D.Descricao END)||' '||SUBSTR(D.Classificacao,7) AS Conta," + Chr(13)
        SQL = SQL + " D.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Debite = '00000-0' THEN  '' ELSE D.Descricao END) AS Descricao ," + Chr(13)
        SQL = SQL + " V.CCusto  AS CCusto ," + Chr(13)
        SQL = SQL + " CC.Nome   AS CCNome ," + Chr(13)
        SQL = SQL + " DECODE(L.Debite,'00000-0',0,V.Valor) * -1 AS Valor" + Chr(13)
        SQL = SQL + " FROM  ContLancamento L,ContPlano D,ContLancamentoCCusto V,CadCCusto CC" + Chr(13)
        SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + " AND   V.CCusto  = CC.Codigo" + Chr(13)
        SQL = SQL + " AND   V.DC = 'D'" + Chr(13)
        SQL = SQL + " AND   L.Debite = D.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Registro BETWEEN " + MSqlStr(TxtRegistroMin) + " AND " + MSqlStr(TxtRegistroMax) + Chr(13)
        SQL = SQL + " AND   L.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   L.Lote BETWEEN " + MSqlStr(TxtLoteMin) + " AND " + MSqlStr(TxtLoteMax) + Chr(13)
        SQL = SQL + " AND   D.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    End If
    If OptDc(2).Value = True Then
        SQL = SQL + " UNION ALL" + Chr(13)
    End If
    If OptDc(1).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " SUBSTR(C.Classificacao,1,6)||' '||(CASE WHEN L.Credite = '00000-0' THEN  '' ELSE C.Descricao END)||' '||SUBSTR(C.Classificacao,7) AS Conta," + Chr(13)
        SQL = SQL + " C.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + " (CASE WHEN L.Credite = '00000-0' THEN  '' ELSE C.Descricao END) AS Descricao ," + Chr(13)
        SQL = SQL + " V.CCusto  AS CCusto ," + Chr(13)
        SQL = SQL + " CC.Nome   AS CCNome ," + Chr(13)
        SQL = SQL + " DECODE(L.Credite,'00000-0',0,V.Valor) AS Valor" + Chr(13)
        SQL = SQL + " FROM  ContLancamento L,ContPlano C,ContLancamentoCCusto V,CadCCusto CC" + Chr(13)
        SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + " AND   V.CCusto  = CC.Codigo" + Chr(13)
        SQL = SQL + " AND   V.DC = 'C'" + Chr(13)
        SQL = SQL + " AND   L.Credite = C.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = C.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Registro BETWEEN " + MSqlStr(TxtRegistroMin) + " AND " + MSqlStr(TxtRegistroMax) + Chr(13)
        SQL = SQL + " AND   L.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   L.Lote BETWEEN " + MSqlStr(TxtLoteMin) + " AND " + MSqlStr(TxtLoteMax) + Chr(13)
        SQL = SQL + " AND   C.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
    End If
    SQL = SQL + ") A" + Chr(13)
    SQL = SQL + "GROUP BY Classificacao,Descricao,CCusto,CCNome,Conta"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX CCusto ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (CCusto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Redutor,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classificacao ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Classificacao,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkTodas.Value = 1 Then
        '****************************************************************************************************************************
        Me.Caption = "Gerando Contas Não Movimentada ...": DoEvents
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Classificacao,Descricao,CCusto,CcNome,Total,Conta) " + Chr(13)
        SQL = SQL + " SELECT Classificacao,Descricao,'00000','NÃO DEFINIDO','0',SUBSTR(Classificacao, 1, 6) || ' ' || SUBSTR(Descricao || '                              ',1,31) || SUBSTR(Classificacao, 7)" + Chr(13)
        SQL = SQL + " FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND  Classificacao IN (SELECT Classificacao FROM ContPlano" + Chr(13)
        SQL = SQL + "                        WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                        AND Elementar = 'E'" + Chr(13)
        SQL = SQL + "                        AND Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
        SQL = SQL + "                        MINUS" + Chr(13)
        SQL = SQL + "                        SELECT Classificacao FROM " + "T" + UsuarioCodigo + "_ContLancamentoCCRel " + Chr(13)
        SQL = SQL + "                       ) "
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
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
    If UCase(Rpt) = UCase("ContLancamentoCcusto.rpt") Then Sql_ContLancamentoCcusto
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContLancamentoData.rpt") Then Sql_ContLancamentoData
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContLancamentoRel.rpt") Then Sql_ContLancamentoRel
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContLancamentoVinculo.rpt") Then Sql_ContLancamentoVinculo
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Sql_ContLancamentoCcusto()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTO.REGISTRO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTO.CCUSTO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTO.DC," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTO.VALOR," + Chr(13)
    SQL = SQL + "     CADCCUSTO.NOME," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.DATA," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.DEBITE," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.CREDITE," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.HISTORICO" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CONTLANCAMENTOCCUSTO CONTLANCAMENTOCCUSTO," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CADCCUSTO CADCCUSTO," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_CONTLANCAMENTOREL CONTLANCAMENTOREL" + Chr(13)
    SQL = SQL + " WHERE CONTLANCAMENTOCCUSTO.CCUSTO = CADCCUSTO.CODIGO" + Chr(13)
    SQL = SQL + " AND   CONTLANCAMENTOCCUSTO.REGISTRO = CONTLANCAMENTOREL.REGISTRO" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTO.REGISTRO ASC," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTO.CCUSTO ASC" + Chr(13)
End Sub
'*********************************************************************************************************************************
Private Sub Sql_ContLancamentoData()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "  CONTLANCAMENTOREL.REGISTRO," + Chr(13)
    SQL = SQL + "  CONTLANCAMENTOREL.EMPRESA," + Chr(13)
    SQL = SQL + "  CONTLANCAMENTOREL.DATA," + Chr(13)
    SQL = SQL + "  CONTLANCAMENTOREL.LOTE," + Chr(13)
    SQL = SQL + "  CONTLANCAMENTOREL.DEBITE," + Chr(13)
    SQL = SQL + "  CONTLANCAMENTOREL.VRDEBITE," + Chr(13)
    SQL = SQL + "  CONTLANCAMENTOREL.CREDITE," + Chr(13)
    SQL = SQL + "  CONTLANCAMENTOREL.VRCREDITE," + Chr(13)
    SQL = SQL + "  CONTLANCAMENTOREL.HISTORICO" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_CONTLANCAMENTOREL CONTLANCAMENTOREL" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.DATA ASC," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.REGISTRO ASC" + Chr(13)
End Sub
'*********************************************************************************************************************************
Private Sub Sql_ContLancamentoRel()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.REGISTRO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.DATA," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.REDUTOR," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.CLASSIFICACAO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.DESCRICAO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.VALOR," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.DEBITE," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.CREDITE," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.HISTORICO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTOREL.CCUSTO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTOREL.NOME," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTOREL.VRDEBITE," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOCCUSTOREL.VRCREDITE" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_CONTLANCAMENTOREL CONTLANCAMENTOREL," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_CONTLANCAMENTOCCUSTOREL CONTLANCAMENTOCCUSTOREL" + Chr(13)
    SQL = SQL + " WHERE CONTLANCAMENTOREL.REGISTRO = CONTLANCAMENTOCCUSTOREL.REGISTRO" + Chr(13)
    SQL = SQL + " AND   CONTLANCAMENTOREL.EMPRESA = CONTLANCAMENTOCCUSTOREL.EMPRESA" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOREL.CLASSIFICACAO ASC" + Chr(13)
End Sub
'*********************************************************************************************************************************
Private Sub Sql_ContLancamentoVinculo()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.REGISTRO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.EMPRESA," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.SEQUENCIA," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.TIPO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.DOCUMENTO," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.REFREG," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.REFCOD," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.REFNOM," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.REFCPF," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.REFAUX," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.VALOR," + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINC.NOME" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CONTLANCAMENTOVINCULO CONTLANCAMENTOVINCULO," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CONTLANCAMENTOVINC CONTLANCAMENTOVINC" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.TIPO = CONTLANCAMENTOVINC.REGISTRO" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CONTLANCAMENTOVINCULO.REGISTRO ASC" + Chr(13)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtRegistroMin_GotFocus()
    TxtRegistroMin.SelStart = 0
    TxtRegistroMin.SelLength = Len(TxtRegistroMin)
End Sub
Private Sub TxtRegistroMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistroMin = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistroMin
        FrmGridContLancamento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistroMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdCancel_Click: Exit Sub
    KeyAscii = Asc(UCase$(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegistroMin_LostFocus()
    MensStatusBar ""
    If TxtRegistroMin <> "" Then
        MascTip = "##########": MascCpo$ = TxtRegistroMin: Mascara: TxtRegistroMin = MascRet
    End If
End Sub
Private Sub TxtRegistroMax_GotFocus()
    TxtRegistroMax.SelStart = 0
    TxtRegistroMax.SelLength = Len(TxtRegistroMax)
End Sub
Private Sub TxtRegistroMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistroMax = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistroMax
        FrmGridContLancamento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistroMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdCancel_Click: Exit Sub
    KeyAscii = Asc(UCase$(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegistroMax_LostFocus()
    MensStatusBar ""
    If TxtRegistroMax <> "" Then
        MascTip = "##########": MascCpo$ = TxtRegistroMax: Mascara: TxtRegistroMax = MascRet
    End If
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
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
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
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
    End If
    TxtDataMax.BackColor = &H80000005
End Sub
Private Sub TxtLoteMin_GotFocus()
    TxtLoteMin.SelStart = 0
    TxtLoteMin.SelLength = Len(TxtLoteMin)
    TxtLoteMin.BackColor = &H80000016
End Sub
Private Sub TxtLoteMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLoteMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLoteMin_LostFocus()
    MensStatusBar ""
    If Len(TxtLoteMin) <> 0 Then
        MascTip = "######": MascCpo = TxtLoteMin: Mascara: TxtLoteMin = MascRet
    End If
    TxtLoteMin.BackColor = &H80000005
End Sub
Private Sub TxtLoteMax_GotFocus()
    TxtLoteMax.SelStart = 0
    TxtLoteMax.SelLength = Len(TxtLoteMax)
    TxtLoteMax.BackColor = &H80000016
End Sub
Private Sub TxtLoteMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLoteMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLoteMax_LostFocus()
    MensStatusBar ""
    If Len(TxtLoteMax) <> 0 Then
        MascTip = "######": MascCpo = TxtLoteMax: Mascara: TxtLoteMax = MascRet
    End If
    TxtLoteMax.BackColor = &H80000005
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
    End If
    If MVal(TxtContaMin) < 999999 Then
       TxtContaMin = Left(CStr(MVal(TxtContaMin)) + "0000000000000", 13)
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
    End If
    If MVal(TxtContaMax) < 999999 Then
       TxtContaMax = Left(CStr(MVal(TxtContaMax)) + "9999999999999", 13)
    End If
    TxtContaMax.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
