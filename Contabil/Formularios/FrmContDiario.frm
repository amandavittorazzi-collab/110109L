VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContDiario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Diários Contábeis"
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
   Icon            =   "FrmContDiario.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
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
         Picture         =   "FrmContDiario.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   5200
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   900
         Left            =   800
         Picture         =   "FrmContDiario.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   5200
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4500
         Left            =   690
         TabIndex        =   1
         Top             =   270
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   7937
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
         Begin VB.TextBox TxtLivro 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   6240
            MaxLength       =   5
            TabIndex        =   6
            Top             =   540
            Width           =   825
         End
         Begin VB.TextBox TxtFolha 
            Alignment       =   2  'Center
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   6240
            MaxLength       =   5
            TabIndex        =   8
            Top             =   930
            Width           =   825
         End
         Begin VB.Frame Frame1 
            Height          =   2685
            Left            =   4635
            TabIndex        =   9
            Top             =   1620
            Width           =   5220
            Begin VB.PictureBox CmdTodosEmpresa 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   2475
               Picture         =   "FrmContDiario.frx":1A5E
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   31
               ToolTipText     =   "Selecionar Todos"
               Top             =   420
               Width           =   300
            End
            Begin VB.PictureBox CmdNenhumEmpresa 
               BackColor       =   &H8000000D&
               BorderStyle     =   0  'None
               FillStyle       =   0  'Solid
               Height          =   300
               Left            =   2475
               Picture         =   "FrmContDiario.frx":1C28
               ScaleHeight     =   300
               ScaleWidth      =   300
               TabIndex        =   30
               ToolTipText     =   "RemoverTodos da Seleção"
               Top             =   720
               Width           =   300
            End
            Begin VB.ListBox ListaEmpresaSelecionado 
               BackColor       =   &H00E3FDFB&
               Height          =   900
               Left            =   2835
               Sorted          =   -1  'True
               TabIndex        =   29
               Top             =   360
               Width           =   2280
            End
            Begin VB.ListBox ListaEmpresa 
               BackColor       =   &H00E3FDFB&
               Height          =   900
               Left            =   120
               Sorted          =   -1  'True
               TabIndex        =   28
               Top             =   375
               Width           =   2280
            End
            Begin VB.TextBox TxtContaMax 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   13
               TabIndex        =   24
               Top             =   2295
               Width           =   1700
            End
            Begin VB.TextBox TxtContaMin 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   13
               TabIndex        =   22
               Top             =   2295
               Width           =   1700
            End
            Begin VB.TextBox TxtLoteMax 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   6
               TabIndex        =   20
               Top             =   1995
               Width           =   1700
            End
            Begin VB.TextBox TxtLoteMin 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   6
               TabIndex        =   18
               Top             =   1995
               Width           =   1700
            End
            Begin VB.TextBox TxtRegistroMax 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   10
               TabIndex        =   12
               Top             =   1395
               Width           =   1700
            End
            Begin VB.TextBox TxtRegistroMin 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   10
               TabIndex        =   10
               Top             =   1395
               Width           =   1700
            End
            Begin VB.TextBox TxtDataMax 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   10
               TabIndex        =   16
               Top             =   1695
               Width           =   1700
            End
            Begin VB.TextBox TxtDataMin 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   10
               TabIndex        =   14
               Top             =   1695
               Width           =   1700
            End
            Begin VB.Label Label7 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "SELECIONADAS"
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   2835
               TabIndex        =   33
               Top             =   120
               Width           =   2265
            End
            Begin VB.Label Label8 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "EMPRESAS Origem "
               ForeColor       =   &H80000005&
               Height          =   225
               Left            =   120
               TabIndex        =   32
               Top             =   120
               Width           =   2265
            End
            Begin VB.Label LblClass_A 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2955
               TabIndex        =   23
               Top             =   2295
               Width           =   120
            End
            Begin VB.Label LblClass 
               AutoSize        =   -1  'True
               Caption         =   "Classific:"
               Height          =   210
               Left            =   195
               TabIndex        =   21
               Top             =   2295
               Width           =   660
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2955
               TabIndex        =   19
               Top             =   1995
               Width           =   120
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "Lote :"
               Height          =   210
               Left            =   195
               TabIndex        =   17
               Top             =   1995
               Width           =   405
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2955
               TabIndex        =   11
               Top             =   1395
               Width           =   120
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "Registro :"
               Height          =   210
               Left            =   180
               TabIndex        =   27
               Top             =   1395
               Width           =   690
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   2955
               TabIndex        =   15
               Top             =   1695
               Width           =   120
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Data :"
               Height          =   210
               Left            =   195
               TabIndex        =   13
               Top             =   1695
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
               Height          =   2865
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
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   1440
            Left            =   8280
            Picture         =   "FrmContDiario.frx":1DF2
            Top             =   210
            Width           =   1425
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Livro :"
            Height          =   210
            Left            =   4755
            TabIndex        =   5
            Top             =   540
            Width           =   450
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Próxima Folha :"
            Height          =   210
            Left            =   4755
            TabIndex        =   7
            Top             =   990
            Width           =   1095
         End
      End
   End
End
Attribute VB_Name = "FrmContDiario"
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
    '****************************************************************************************************************************
    '**************** Empresa Origem Dos Lançamentos*****************************************************************************
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <>'00'" + Chr(13)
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
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    Print #1, Tit
    Print #1, "Diário Conta                            ContDiarioConta.rpt"
    Print #1, "Diário Conta - Pagina                   ContDiarioContaPg.rpt"
    Print #1, "Diário D/C                              ContDiarioDC.rpt"
    Print #1, "Diário D/C - Pagina                     ContDiarioDCPg.rpt"
   'Print #1, "Diário Arq. Magnético                   ContDiarioArqMag.rpt"
   'Print #1, "Diário C/Balanco                        ContDiarioBalanco.rpt"
   'Print #1, "Diário Conta - Pagina Infinito          ContDiarioContaInf.rpt"
   'Print #1, "Diário D/C Formato TEXTO                ContDiarioDCT.rpt"
   'Print #1, "Diário Encadernação                     ContDiarioContaEn.rpt"
   'Print #1, "Diário Encadernação - Pagina            ContDiarioContaEnPg.rpt"
    Close #1
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        Nome = Trim(Left(WW, 40))
        Rpt = UCase(Trim(Mid(WW, 41)))
        Rpt = Replace(Rpt, UCase(".Rpt"), "")
        If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
            ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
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
'********************************************************************************************************************************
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
   If UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)) = UCase("ContDiarioContaEn") Or UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)) = UCase("ContDiarioContaEnPg") Then
    LblClass.Visible = False
    LblClass_A.Visible = False
    TxtContaMin.Visible = False
    TxtContaMax.Visible = False
   Else
    LblClass.Visible = True
    LblClass_A.Visible = True
    TxtContaMin.Visible = True
    TxtContaMax.Visible = True
   End If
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
    TxtRegistroMin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegistroMax = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT MIN(Lote) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtLoteMin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Lote) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtLoteMax = TblCons(0)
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
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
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
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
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
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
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
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Origem") + Chr(13)
    SQL = SQL + " ) A"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtContaMax = MNull(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdOk_Click()
    '*******************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '*******************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then ListaEmpresa.SetFocus: Exit Sub
    If TxtRegistroMin = "" Then TxtRegistroMin.SetFocus: Exit Sub
    If TxtRegistroMax = "" Then TxtRegistroMax.SetFocus: Exit Sub
    If TxtDataMin = "" Then TxtDataMin.SetFocus: Exit Sub
    If TxtDataMax = "" Then TxtDataMax.SetFocus: Exit Sub
    If TxtLoteMin = "" Then TxtLoteMin.SetFocus: Exit Sub
    If TxtLoteMax = "" Then TxtLoteMax.SetFocus: Exit Sub
    If TxtContaMin = "" Then TxtContaMin.SetFocus: Exit Sub
    If TxtContaMax = "" Then TxtContaMax.SetFocus: Exit Sub
    '*******************************************************
    Screen.MousePointer = vbHourglass
    '*******************************************************
    Titulo = Me.Caption
    '*******************************************************
    If TxtLivro = "" Then TxtLivro = "1"
    If TxtFolha = "" Then TxtFolha = "2"
    OrigemSelecionada = ""
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
       If OrigemSelecionada = "" Then
           OrigemSelecionada = "Origem Lanctos:" + Trim(Left(ListaEmpresaSelecionado.List(A), 2))
       Else
           OrigemSelecionada = OrigemSelecionada + "," + Trim(Left(ListaEmpresaSelecionado.List(A), 2))
       End If
    Next A
    '*******************************************************
    Me.Caption = "CRIANDO A TABELA TEMPORÁRIA...."
    '*******************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_" + "ContDiarioPgRel"
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_" + "ContDiarioPgRel"
    SQL = SQL + " ("
    SQL = SQL + " Empresa VARCHAR2(2) ,"
    SQL = SQL + " Livro NUMBER(3) ,"
    SQL = SQL + " Folha NUMBER(4),"
    SQL = SQL + " Origem VARCHAR2(100))"
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_" + "ContDiarioPgRel"
    SQL = SQL + "(Empresa,Livro,Folha, Origem) VALUES (" + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(TxtLivro) + "," + MSqlStr(MFormat(Val(TxtFolha) - 1, "####"))
    SQL = SQL + ", " + MSqlStr(OrigemSelecionada) + ")"
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContDiarioRel"
    AbreTabela.SqlSELECT (SQL)
    If UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)) = UCase("ContDiarioContaEn") Or UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)) = UCase("ContDiarioContaEnPg") Then
        '****************************************************************************************************************************
        Me.Caption = "INSERINDO LANÇAMENTOS ..."
        '****************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContDiarioRel (" + Chr(13)
        SQL = SQL + " REGISTRO              VARCHAR2(10)  ," + Chr(13)
        SQL = SQL + " EMPRESA               VARCHAR2(2)   ," + Chr(13)
        SQL = SQL + " DATA                  DATE          ," + Chr(13)
        SQL = SQL + " LOTE                  VARCHAR2(6)   ," + Chr(13)
        SQL = SQL + " CLASSIFICACAODEBITE   VARCHAR2(13)  ," + Chr(13)
        SQL = SQL + " CLASSIFICACAOCREDITE  VARCHAR2(13)  ," + Chr(13)
        SQL = SQL + " HISTORICO             VARCHAR2(512) ," + Chr(13)
        SQL = SQL + " VALOR                 NUMBER(16,4)  )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContDiarioRel " + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " SELECT  " + Chr(13)
        SQL = SQL + " L.Registro as Registro ," + Chr(13)
        SQL = SQL + " L.Empresa as Empresa ," + Chr(13)
        SQL = SQL + " L.Data as Data ," + Chr(13)
        SQL = SQL + " L.Lote as Lote ," + Chr(13)
        SQL = SQL + " D.Classificacao  AS ClassificacaoDebite ," + Chr(13)
        SQL = SQL + " C.Classificacao  AS ClassificacaoCredite ," + Chr(13)
        SQL = SQL + " L.Historico as Historico ," + Chr(13)
        SQL = SQL + " L.Valor AS Valor" + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " ContLancamento L," + Chr(13)
        SQL = SQL + " ContPlano D, " + Chr(13)
        SQL = SQL + " ContPlano c  " + Chr(13)
        SQL = SQL + " WHERE L.Debite = D.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa = D.Empresa " + Chr(13)
        SQL = SQL + " AND   L.Credite = C.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa = C.Empresa " + Chr(13)
        SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   L.Registro " + MSqlStrBt(TxtRegistroMin, TxtRegistroMax) + Chr(13)
        SQL = SQL + " AND   L.Data " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
        SQL = SQL + " AND   L.Lote " + MSqlStrBt(TxtLoteMin, TxtLoteMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "L.Origem") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        '****************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContDiarioRel (" + Chr(13)
        SQL = SQL + " REGISTRO              VARCHAR2(10)  ," + Chr(13)
        SQL = SQL + " EMPRESA               VARCHAR2(2)   ," + Chr(13)
        SQL = SQL + " DATA                  DATE          ," + Chr(13)
        SQL = SQL + " LOTE                  VARCHAR2(6)   ," + Chr(13)
        SQL = SQL + " CLASSIFICACAO         VARCHAR2(13)  ," + Chr(13)
        SQL = SQL + " DEBITE                VARCHAR2(7)   ," + Chr(13)
        SQL = SQL + " CLASSIFICACAODEBITE   VARCHAR2(13)  ," + Chr(13)
        SQL = SQL + " DESCRICAODEBITE       VARCHAR2(50)  ," + Chr(13)
        SQL = SQL + " CREDITE               VARCHAR2(7)   ," + Chr(13)
        SQL = SQL + " CLASSIFICACAOCREDITE  VARCHAR2(13)  ," + Chr(13)
        SQL = SQL + " DESCRICAOCREDITE      VARCHAR2(50)  ," + Chr(13)
        SQL = SQL + " VRDEBITE              NUMBER(16,4)  ," + Chr(13)
        SQL = SQL + " VRCREDITE             NUMBER(16,4)  ," + Chr(13)
        SQL = SQL + " HISTORICO             VARCHAR2(512) ," + Chr(13)
        SQL = SQL + " ORIGEM                VARCHAR2(2)   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContDiarioRel " + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " SELECT  " + Chr(13)
        SQL = SQL + " ContLancamento.Registro as Registro ," + Chr(13)
        SQL = SQL + " ContLancamento.Empresa as Empresa ," + Chr(13)
        SQL = SQL + " ContLancamento.Data as Data ," + Chr(13)
        SQL = SQL + " ContLancamento.Lote as Lote ," + Chr(13)
        SQL = SQL + " ContPlano.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + " ContLancamento.Debite  AS Debite ," + Chr(13)
        SQL = SQL + " ContPlano.Classificacao  AS ClassificacaoDebite ," + Chr(13)
        SQL = SQL + " ContPlano.Descricao AS DescricaoDebite ," + Chr(13)
        SQL = SQL + AspTip + "00000-0" + AspTip + " AS Credite ," + Chr(13)
        SQL = SQL + AspTip + Space(13) + AspTip + " AS ClassificacaoCredite  ," + Chr(13)
        SQL = SQL + AspTip + Space(50) + AspTip + " AS DescricaoCredite  ," + Chr(13)
        SQL = SQL + " ContLancamento.Valor AS VrDebite ," + Chr(13)
        SQL = SQL + " 0 AS VrCredite ," + Chr(13)
        SQL = SQL + " ContLancamento.Historico AS Historico ," + Chr(13)
        SQL = SQL + " ContLancamento.Origem AS Origem " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " ContLancamento," + Chr(13)
        SQL = SQL + " ContPlano " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " ContLancamento.Debite = ContPlano.Redutor " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " ContLancamento.Registro BETWEEN " + AspTip + TxtRegistroMin + AspTip + " AND " + AspTip + TxtRegistroMax + AspTip + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: DataMin = MascRetSql
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: DataMax = MascRetSql
        SQL = SQL + " ContLancamento.Data BETWEEN " + DataMin + " AND " + DataMax + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " ContLancamento.Lote BETWEEN " + AspTip + TxtLoteMin + AspTip + " AND " + AspTip + TxtLoteMax + AspTip + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "ContLancamento.Origem") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Me.Caption = "INSERINDO LANÇAMENTOS A CRÉDITO ..."
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContDiarioRel" + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " ContLancamento.Registro ," + Chr(13)
        SQL = SQL + " ContLancamento.Empresa as Empresa ," + Chr(13)
        SQL = SQL + " ContLancamento.Data as Data ," + Chr(13)
        SQL = SQL + " ContLancamento.Lote as Lote ," + Chr(13)
        SQL = SQL + " ContPlano.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + AspTip + "00000-0" + AspTip + " AS  Debite ," + Chr(13)
        SQL = SQL + AspTip + Space(13) + AspTip + " AS ClassificacaoDebite  ," + Chr(13)
        SQL = SQL + AspTip + Space(50) + AspTip + " AS DescricaoDebite  ," + Chr(13)
        SQL = SQL + " ContLancamento.Credite  AS Credite ," + Chr(13)
        SQL = SQL + " ContPlano.Classificacao  AS ClassificacaoCredite ," + Chr(13)
        SQL = SQL + " ContPlano.Descricao AS DescricaoCredite ," + Chr(13)
        SQL = SQL + " 0 AS VrDebite ," + Chr(13)
        SQL = SQL + " ContLancamento.Valor AS VrCredite ," + Chr(13)
        SQL = SQL + " ContLancamento.Historico AS Historico ," + Chr(13)
        SQL = SQL + " ContLancamento.Origem AS Origem " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " ContLancamento ," + Chr(13)
        SQL = SQL + " ContPlano " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " ContLancamento.Credite = ContPlano.Redutor " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " ContLancamento.Registro BETWEEN " + AspTip + TxtRegistroMin + AspTip + " AND " + AspTip + TxtRegistroMax + AspTip + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: DataMin = MascRetSql
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: DataMax = MascRetSql
        SQL = SQL + " ContLancamento.Data BETWEEN " + DataMin + " AND " + DataMax + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " ContLancamento.Lote BETWEEN " + AspTip + TxtLoteMin + AspTip + " AND " + AspTip + TxtLoteMax + AspTip + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "ContLancamento.Origem") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Me.Caption = "CRIANDO INDICES ..."
        '****************************************************************************************************************************
        SQL = " CREATE INDEX Classificacao ON " + "T" + UsuarioCodigo + "_ContDiarioRel (Classificacao) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Me.Caption = "ELIMINANDO REGISTROS FORA DA CLASSIFICAÇÃO ..."
        '****************************************************************************************************************************
        SQL = "DELETE " + "T" + UsuarioCodigo + "_ContDiarioRel WHERE Classificacao <  " + MSqlStr(TxtContaMin) + " OR Classificacao >  " + MSqlStr(TxtContaMax)
        AbreTabela.SqlSELECT (SQL)
    End If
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
    If UCase(Rpt) = UCase("ContDiarioConta.rpt") Then Sql_ContDiarioConta
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContDiarioContaPg.rpt") Then Sql_ContDiarioContaPg
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContDiarioDC.rpt") Then Sql_ContDiarioDC
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContDiarioDCPg.rpt") Then Sql_ContDiarioDCPg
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
'********************************************************************************************************************************
Private Sub Sql_ContDiarioConta()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContDiarioRel.Registro," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Data," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Lote," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContDiarioRel.VrDebite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.VrCredite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Historico," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Origem," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Livro," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Folha," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Origem," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.CnpjCpf," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcao," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CrcUf," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcaoDiretoR," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContDiarioRel ContDiarioRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContDiarioPgRel ContDiarioPgRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContDiarioRel.Empresa = ContDiarioPgRel.Empresa" + Chr(13)
    SQL = SQL + "     AND   ContDiarioRel.Classificacao = ContPlano.Classificacao" + Chr(13)
    SQL = SQL + "     AND   ContDiarioRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + "     AND   ContDiarioRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + "     AND   ContDiarioRel.Empresa = ContContador.Empresa" + Chr(13)
    SQL = SQL + "     AND   ContDiarioRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + "     AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + "     AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContDiarioRel.Classificacao ASC," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Data ASC," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Registro ASC" + Chr(13)
End Sub
Private Sub Sql_ContDiarioContaPg()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContDiarioRel.Registro," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Data," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Lote," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContDiarioRel.VrDebite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.VrCredite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Historico," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Origem," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Livro," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Folha," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Origem," + Chr(13)
    SQL = SQL + "     ContPlano.Descricao," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.CnpjCpf," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcao," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CrcUf," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcaoDiretoR," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + "     FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContDiarioRel ContDiarioRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContDiarioPgRel ContDiarioPgRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContPlano ContPlano," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContDiarioRel.Empresa = ContDiarioPgRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Classificacao = ContPlano.Classificacao" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = ContPlano.Empresa" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = ContContador.Empresa" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContDiarioRel.Classificacao ASC," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Data ASC," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Registro ASC" + Chr(13)
End Sub
Private Sub Sql_ContDiarioDC()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContDiarioRel.Registro," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Data," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Lote," + Chr(13)
    SQL = SQL + "     ContDiarioRel.ClassificacaoDebite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.DescricaoDebite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.ClassificacaoCredite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.DescricaoCredite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.VrDebite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.VrCredite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Historico," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Origem," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Livro," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Folha," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Origem," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.CnpjCpf," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcao," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CrcUf," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcaoDiretoR," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContDiarioRel ContDiarioRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContDiarioPgRel ContDiarioPgRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE ContDiarioRel.Empresa = ContDiarioPgRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = ContContador.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContDiarioRel.Data ASC," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Registro ASC" + Chr(13)
End Sub
Private Sub Sql_ContDiarioDCPg()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContDiarioRel.Registro," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Data," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Lote," + Chr(13)
    SQL = SQL + "     ContDiarioRel.ClassificacaoDebite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.DescricaoDebite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.ClassificacaoCredite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.DescricaoCredite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.VrDebite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.VrCredite," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Historico," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Origem," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Livro," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Folha," + Chr(13)
    SQL = SQL + "     ContDiarioPgRel.Origem," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.CnpjCpf," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcao," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CrcUf," + Chr(13)
    SQL = SQL + "     ContContador.QualIFIcAcaoDiretoR," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContDiarioRel ContDiarioRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContDiarioPgRel ContDiarioPgRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE ContDiarioRel.Empresa = ContDiarioPgRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContDiarioRel.Empresa = ContContador.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContDiarioRel.Data ASC," + Chr(13)
    SQL = SQL + "     ContDiarioRel.Registro ASC" + Chr(13)
End Sub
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
Private Sub TxtLivro_GotFocus()
    TxtLivro.SelStart = 0
    TxtLivro.SelLength = Len(TxtLivro)
    TxtLivro.BackColor = &H80000016
End Sub
Private Sub TxtLivro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLivro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLivro_LostFocus()
    If Len(TxtLivro) <> 0 Then
        MascTip = "###": MascCpo = TxtLivro: Mascara: TxtLivro = MascRet
    End If
    TxtLivro.BackColor = &H80000005
End Sub
Private Sub TxtFolha_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFolha.SelStart = 0
    TxtFolha.SelLength = Len(TxtFolha)
    TxtFolha.BackColor = &H80000016
End Sub
Private Sub TxtFolha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFolha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtFolha_LostFocus()
    MensStatusBar ""
    If Len(TxtFolha) <> 0 Then
        MascTip = "####": MascCpo = TxtFolha: Mascara: TxtFolha = MascRet
    End If
    TxtFolha.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
