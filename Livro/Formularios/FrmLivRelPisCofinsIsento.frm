VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelPisCofinsIsento 
   Caption         =   "Relatório de Valores de Entradas e Saidas de Produtos"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11475
   Icon            =   "FrmLivRelPisCofinsIsento.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6315
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      Begin VB.CheckBox ChkTodosTipo 
         Caption         =   "Check1"
         Height          =   225
         Left            =   5445
         TabIndex        =   12
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   2520
         Width           =   180
      End
      Begin VB.ListBox ListaTipoProduto 
         BackColor       =   &H00E3FDFB&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3000
         Left            =   5400
         Style           =   1  'Checkbox
         TabIndex        =   11
         Top             =   2760
         Width           =   5565
      End
      Begin VB.Frame Frame2 
         Caption         =   "Opções de Relatório"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   700
         TabIndex        =   8
         Top             =   1440
         Width           =   3615
         Begin VB.OptionButton OptSai 
            Caption         =   "Relatório de Saída de Pis e Cofins"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   240
            TabIndex        =   10
            Top             =   1200
            Width           =   3015
         End
         Begin VB.OptionButton OptEnt 
            Caption         =   "Relatório de Entrada de Pis e Cofins"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   240
            TabIndex        =   9
            Top             =   480
            Value           =   -1  'True
            Width           =   3015
         End
      End
      Begin VB.CheckBox ChkTodosEmp 
         Caption         =   "Check1"
         Height          =   225
         Left            =   5445
         TabIndex        =   6
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   480
         Width           =   180
      End
      Begin VB.ListBox ListaEmpresa 
         BackColor       =   &H00E3FDFB&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1740
         Left            =   5400
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   5
         Top             =   720
         Width           =   5565
      End
      Begin VB.TextBox TxtDatMax 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3200
         MaxLength       =   10
         TabIndex        =   4
         Top             =   4000
         Width           =   1200
      End
      Begin VB.TextBox TxtDatMin 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1300
         MaxLength       =   10
         TabIndex        =   2
         Top             =   4000
         Width           =   1200
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2250
         Top             =   5280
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
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   450
         Left            =   2850
         TabIndex        =   14
         ToolTipText     =   "Sair"
         Top             =   5300
         Width           =   1800
         _Version        =   65536
         _ExtentX        =   3175
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelPisCofinsIsento.frx":08CA
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   450
         Left            =   270
         TabIndex        =   15
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5300
         Width           =   1800
         _Version        =   65536
         _ExtentX        =   3175
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelPisCofinsIsento.frx":0BE4
      End
      Begin VB.Label LblTipo 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "TIPO DE PRODUTO"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   5400
         TabIndex        =   13
         Top             =   2520
         Width           =   5540
      End
      Begin VB.Label LblEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Index           =   0
         Left            =   5400
         TabIndex        =   7
         Top             =   480
         Width           =   5540
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "A"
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
         Left            =   2800
         TabIndex        =   3
         Top             =   4000
         Width           =   120
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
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
         Left            =   510
         TabIndex        =   1
         Top             =   4000
         Width           =   435
      End
   End
End
Attribute VB_Name = "FrmLivRelPisCofinsIsento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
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
    CarregaEmpresa
    CarregaTipo
End Sub
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ChkTodosEmp.Value = 0
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE Codigo <> '00'" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaTipo()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaTipoProduto.Clear
    ChkTodosTipo.Value = 0
    '****************************************************************************************************************************
    SQL = "     SELECT CodTipoProduto, " + Chr(13)
    SQL = SQL + "      TipoProduto" + Chr(13)
    SQL = SQL + " FROM CadProduto" + Chr(13)
    SQL = SQL + "WHERE CodTipoProduto IS NOT NULL" + Chr(13)
    SQL = SQL + "  AND TipoProduto IS NOT NULL" + Chr(13)
    SQL = SQL + "GROUP BY CodTipoProduto," + Chr(13)
    SQL = SQL + "         TipoProduto" + Chr(13)
    SQL = SQL + " ORDER BY 1" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaTipoProduto.AddItem (MLeftSt(CStr(TblCons("CodTipoProduto")) + "-" + TblCons("TipoProduto"), 300) + PFormat(TblCons("CodTipoProduto"), "##########"))
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ChkTodosEmp_Click()
    If ChkTodosEmp.Value = 1 Then
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = False
       Next A
    End If
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
End Sub
Private Sub ChkTodosTipo_Click()
    If ChkTodosTipo.Value = 1 Then
       For A = 0 To ListaTipoProduto.ListCount - 1
           ListaTipoProduto.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaTipoProduto.ListCount - 1
           ListaTipoProduto.Selected(A) = False
       Next A
    End If
    ListaTipoProduto.ListIndex = -1
    ListaTipoProduto.TopIndex = 0
End Sub
Private Sub CmdFiltrar_Click()
    If PLstCount(ListaEmpresa) = 0 Then
           Me.Hide
           MsgBox "Selecione pelo menos uma Empresa", vbInformation, "Atenção !!!"
           Me.Show
           Exit Sub
    End If
    If PLstCount(ListaTipoProduto) = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos um Tipo", vbInformation, "Atenção !!!"
        Me.Show
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim Empresas As String
    Empresas = "Empresas: "
    For EmpLoop = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(EmpLoop) = True Then
            If Empresas = "Empresas: " Then
                Empresas = Empresas + Left(ListaEmpresa.List(EmpLoop), 2)
            Else
                Empresas = Empresas + ", " + Left(ListaEmpresa.List(EmpLoop), 2)
            End If
        End If
    Next EmpLoop
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + "  Empresa  VARCHAR(2)," + Chr(13)
    SQL = SQL + "  Marcadas VARCHAR(1024)," + Chr(13)
    SQL = SQL + "  Periodo VARCHAR(33)" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (Empresa,Periodo,Marcadas)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresa.List(A), 2)) + ","
        SQL = SQL + MSqlStr("PERÍODO: " + TxtDatMin + " A " + TxtDatMax) + ","
        SQL = SQL + MSqlStr(Empresas) + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    If OptEnt.Value = True Then
        GeraEntrada
    ElseIf OptSai.Value = True Then
        GeraSaida
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub GeraEntrada()
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivRelPisCofinsIsentoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivRelPisCofinsIsentoRel AS" + Chr(13)
    SQL = SQL + " SELECT G.Empresa                              AS Empresa  " + "," + Chr(13)
    SQL = SQL + " I.Produto                                     AS Produto  " + "," + Chr(13)
    SQL = SQL + " P.NomeComplementar                            AS Nome     " + "," + Chr(13)
    SQL = SQL + " P.TipoProduto                                 AS Tipo     " + "," + Chr(13)
    SQL = SQL + " SUM(I.Total)                                  AS Entradas " + " " + Chr(13)
    SQL = SQL + " FROM EstGems G,EstGemsItem I,CadProduto P,CadTipoMovimento T " + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento = T.Codigo" + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1', '2')" + Chr(13)
    SQL = SQL + " AND   T.IncidentePisCofins IS NOT NULL" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaTipoProduto, 10, "R", True, "P.CodTipoProduto") + Chr(13)
    SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + " GROUP BY I.Produto  " + "," + Chr(13)
    SQL = SQL + " G.Empresa           " + "," + Chr(13)
    SQL = SQL + " P.TipoProduto       " + ", " + Chr(13)
    SQL = SQL + " P.NomeComplementar" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivRelPisCofinsIsentoEnt.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + "LivRelPisCofinsIsentoEnt.Rpt"
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivRelPisCofinsIsentoEnt.rpt") Then
        '************************************************************************************************************************
        Sql_LivRelPisCofinsIsentoEnt
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
End Sub
Private Sub Sql_LivRelPisCofinsIsentoEnt()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Empresa," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Produto," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Nome," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Tipo," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Entradas," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Marcadas," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivRelPisCofinsIsentoRel LivRelPisCofinsIsentoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs" + Chr(13)
    SQL = SQL + " WHERE LivRelPisCofinsIsentoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivRelPisCofinsIsentoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivRelPisCofinsIsentoRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Tipo ASC," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Nome ASC," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Produto ASC" + Chr(13)
End Sub
Private Sub GeraSaida()
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivRelPisCofinsIsentoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivRelPisCofinsIsentoRel AS" + Chr(13)
    SQL = SQL + " SELECT Empresa," + Chr(13)
    SQL = SQL + "        Produto," + Chr(13)
    SQL = SQL + "        Nome," + Chr(13)
    SQL = SQL + "        Tipo," + Chr(13)
    SQL = SQL + "        SUM (Saida) AS Saida" + Chr(13)
    SQL = SQL + "       FROM (" + Chr(13)
    SQL = SQL + "             SELECT V.Empresa           AS Empresa," + Chr(13)
    SQL = SQL + "                    VI.Produto          AS Produto," + Chr(13)
    SQL = SQL + "                    C.NomeComplementar  AS Nome," + Chr(13)
    SQL = SQL + "                    C.TipoProduto       AS Tipo," + Chr(13)
    SQL = SQL + "                    SUM(VI.Total)       As Saida" + Chr(13)
    SQL = SQL + "               FROM VendaPedido     V," + Chr(13)
    SQL = SQL + "                    VendaPedidoItem VI," + Chr(13)
    SQL = SQL + "                    CadProduto C" + Chr(13)
    SQL = SQL + "              WHERE V.Registro = VI.Registro" + Chr(13)
    SQL = SQL + "                AND C.Codigo = VI.Produto" + Chr(13)
    SQL = SQL + "                AND V.EntSai = 'S'" + Chr(13)
    SQL = SQL + "                AND SUBSTR(V.Cfop,2,3) <> '929'" + Chr(13)
    SQL = SQL + "                AND V.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins IS NOT NULL)" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaTipoProduto, 10, "R", True, "C.CodTipoProduto") + Chr(13)
    SQL = SQL + "                AND V.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "          GROUP BY  V.Empresa," + Chr(13)
    SQL = SQL + "                    VI.Produto," + Chr(13)
    SQL = SQL + "                    C.NomeComplementar," + Chr(13)
    SQL = SQL + "                    C.TipoProduto" + Chr(13)
    SQL = SQL + "          UNION" + Chr(13)
    SQL = SQL + "             SELECT VE.Empresa          AS Empresa," + Chr(13)
    SQL = SQL + "                    PR.Produto          AS Produto," + Chr(13)
    SQL = SQL + "                    C.NomeComplementar  AS Nome," + Chr(13)
    SQL = SQL + "                    C.TipoProduto       AS Tipo," + Chr(13)
    SQL = SQL + "                    SUM(PR.Total)       As Saida" + Chr(13)
    SQL = SQL + "               FROM VendaEcf     VE," + Chr(13)
    SQL = SQL + "                    VendaEcfProd PR," + Chr(13)
    SQL = SQL + "                    CadProduto C" + Chr(13)
    SQL = SQL + "              WHERE VE.Registro = PR.Registro" + Chr(13)
    SQL = SQL + "                AND PR.Produto = C.Codigo" + Chr(13)
    SQL = SQL + "                AND VE.ValorTotal > 0" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VE.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaTipoProduto, 10, "R", True, "C.CodTipoProduto") + Chr(13)
    SQL = SQL + "               AND VE.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "          GROUP BY VE.Empresa," + Chr(13)
    SQL = SQL + "                   PR.Produto," + Chr(13)
    SQL = SQL + "                   C.NomeComplementar," + Chr(13)
    SQL = SQL + "                   C.TipoProduto) A" + Chr(13)
    SQL = SQL + "        GROUP BY Empresa," + Chr(13)
    SQL = SQL + "                 Produto," + Chr(13)
    SQL = SQL + "                 Nome," + Chr(13)
    SQL = SQL + "                 Tipo" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivRelPisCofinsIsentoSai.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + "LivRelPisCofinsIsentoSai.Rpt"
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivRelPisCofinsIsentoSai.rpt") Then
        '************************************************************************************************************************
        Sql_LivRelPisCofinsIsentoSai
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
End Sub
Private Sub Sql_LivRelPisCofinsIsentoSai()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Empresa," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Produto," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Nome," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Tipo," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Saida," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Marcadas," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivRelPisCofinsIsentoRel LivRelPisCofinsIsentoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs" + Chr(13)
    SQL = SQL + " WHERE LivRelPisCofinsIsentoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivRelPisCofinsIsentoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivRelPisCofinsIsentoRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Tipo ASC," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Nome ASC," + Chr(13)
    SQL = SQL + "     LivRelPisCofinsIsentoRel.Produto ASC" + Chr(13)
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}":  Exit Sub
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
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
