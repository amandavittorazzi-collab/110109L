VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContCmv 
   BackColor       =   &H8000000D&
   Caption         =   "Custo de Mercadoria Vendida - CMV"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11505
   FillColor       =   &H8000000D&
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H8000000D&
   Icon            =   "FrmContCmv.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11192
      _StockProps     =   14
      ForeColor       =   -2147483630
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
      ShadowStyle     =   1
      Begin VB.OptionButton OptRel 
         Caption         =   "Sintético por Ano/Mes x Produto"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   1900
         TabIndex        =   15
         Top             =   1290
         Width           =   3225
      End
      Begin VB.OptionButton OptRel 
         Caption         =   "Sintético Data"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   1900
         TabIndex        =   14
         Top             =   990
         Width           =   3225
      End
      Begin VB.OptionButton OptRel 
         Caption         =   "Analitico"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   1900
         TabIndex        =   13
         Top             =   660
         Value           =   -1  'True
         Width           =   3225
      End
      Begin VB.ListBox ListaEmpresa 
         Height          =   2370
         Left            =   6555
         Sorted          =   -1  'True
         TabIndex        =   11
         Top             =   570
         Width           =   3825
      End
      Begin VB.TextBox TxtDataMin 
         Alignment       =   2  'Center
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3795
         MaxLength       =   10
         TabIndex        =   2
         Top             =   3390
         Width           =   1700
      End
      Begin VB.TextBox TxtDataMax 
         Alignment       =   2  'Center
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5895
         MaxLength       =   10
         TabIndex        =   4
         Top             =   3390
         Width           =   1700
      End
      Begin VB.TextBox TxtProdutoMin 
         Alignment       =   2  'Center
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3810
         MaxLength       =   7
         TabIndex        =   6
         Top             =   3810
         Width           =   1700
      End
      Begin VB.TextBox TxtProdutoMax 
         Alignment       =   2  'Center
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5895
         MaxLength       =   7
         TabIndex        =   8
         Top             =   3810
         Width           =   1700
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   1000
         Left            =   5640
         Picture         =   "FrmContCmv.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5000
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   1000
         Left            =   600
         Picture         =   "FrmContCmv.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5000
         Width           =   5000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   390
         Top             =   6120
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
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   6570
         TabIndex        =   12
         Top             =   270
         Width           =   3825
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Data :"
         Height          =   210
         Left            =   2895
         TabIndex        =   1
         Top             =   3390
         Width           =   420
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   5655
         TabIndex        =   3
         Top             =   3390
         Width           =   120
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Produto :"
         Height          =   210
         Left            =   2880
         TabIndex        =   5
         Top             =   3810
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   5655
         TabIndex        =   7
         Top             =   3810
         Width           =   120
      End
   End
End
Attribute VB_Name = "FrmContCmv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    TxtDataMin = MDataPri(TblWorkEmp("Data"))
    TxtDataMax = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    SQL = "SELECT DISTINCT Empresa FROM LivEstMovimento WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
           SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblCons("Empresa"))
           Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
           Ms = TblConsEmp("Codigo") + "-" + TblConsEmp("Nome")
           ListaEmpresa.AddItem (Ms)
           Set TblConsEmp = Nothing
          TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    If ListaEmpresa.ListCount > 0 Then
       ListaEmpresa.ListIndex = 0
    End If
    '****************************************************************************************************************************
    CarregaProduto
End Sub
Private Sub CarregaProduto()
    SQL = "SELECT MIN(Produto) FROM LivEstMovimento WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtProdutoMin = MNull(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT MAX(Produto) FROM LivEstMovimento WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtProdutoMax = MNull(TblCons(0))
    Set TblCons = Nothing
End Sub
Private Sub ListaEmpresa_Click()
    '****************************************************************************************************************************
    TxtDataMin = MDataPri(TblWorkEmp("Data"))
    TxtDataMax = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    CarregaProduto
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
        If Format(TxtDataMin, "MM/YYYY") <> Format(TblWorkEmp("Data"), "MM/YYYY") Then
           TxtDataMin = MDataPri(TblWorkEmp("Data"))
        End If
        CarregaProduto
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
        If Format(TxtDataMax, "MM/YYYY") <> Format(TblWorkEmp("Data"), "MM/YYYY") Then
           TxtDataMax = MDataUlt(TblWorkEmp("Data"))
        End If
        CarregaProduto
    End If
    TxtDataMax.BackColor = &H80000005
End Sub
Private Sub TxtProdutoMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProdutoMin.SelStart = 0
    TxtProdutoMin.SelLength = Len(TxtProdutoMin)
    TxtProdutoMin.BackColor = &H80000016
End Sub
Private Sub TxtProdutoMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProdutoMin = ""
        FocoPoint = True
        Set Foco = Me.TxtProdutoMin
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProdutoMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtProdutoMin_LostFocus()
    MensStatusBar ""
    If Len(TxtProdutoMin) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtProdutoMin: Mascara: TxtProdutoMin = MascRet
        SQL = "SELECT Nome FROM CadProduto WHERE Codigo = " + MSqlStr(TxtProdutoMin) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox TblCons("Nome"), , "Produto..."
        Else
            MsgBox "Não Cadastrado", vbExclamation, "Atenção"
        End If
        Set TblCons = Nothing
    End If
    TxtProdutoMin.BackColor = &H80000005
End Sub
Private Sub TxtProdutoMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProdutoMax.SelStart = 0
    TxtProdutoMax.SelLength = Len(TxtProdutoMax)
    TxtProdutoMax.BackColor = &H80000016
End Sub
Private Sub TxtProdutoMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProdutoMax = ""
        FocoPoint = True
        Set Foco = Me.TxtProdutoMax
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProdutoMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtProdutoMax_LostFocus()
    MensStatusBar ""
    If Len(TxtProdutoMax) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtProdutoMax: Mascara: TxtProdutoMax = MascRet
        SQL = "SELECT Nome FROM CadProduto WHERE Codigo = " + MSqlStr(TxtProdutoMax) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox TblCons("Nome"), , "Produto..."
        Else
            MsgBox "Não Cadastrado", vbExclamation, "Atenção"
        End If
        Set TblCons = Nothing
    End If
    TxtProdutoMax.BackColor = &H80000005
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Limpando Tabela...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContCmvRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Valores ...": DoEvents
    '****************************************************************************************************************************
    If OptRel(0).Value = True Then
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContCmvRel" + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " AS  " + Chr(13)
        SQL = SQL + " SELECT  " + Chr(13)
        SQL = SQL + " Empresa , " + Chr(13)
        SQL = SQL + " Data ," + Chr(13)
        SQL = SQL + " Produto ," + Chr(13)
        SQL = SQL + " SUM(Quantidade) AS Quantidade," + Chr(13)
        SQL = SQL + " SUM(CustoTotal) / SUM(Quantidade) AS Unitario," + Chr(13)
        SQL = SQL + " SUM(CustoTotal) AS Total, " + Chr(13)
        SQL = SQL + " SUM(Quantidade * InicialCm)  / SUM(Quantidade) AS CustoMedio," + Chr(13)
        SQL = SQL + " SUM(Quantidade * InicialCm) AS CMVorDocumento " + Chr(13)
        SQL = SQL + " FROM LivEstMovimento" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SQL = SQL + " AND   Tipo = 'SAIDA.FAT'" + Chr(13)
        SQL = SQL + " AND   Quantidade >0" + Chr(13)
        SQL = SQL + " GROUP BY Empresa,Data,Produto"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If OptRel(1).Value = True Then
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContCmvRel" + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " AS  " + Chr(13)
        SQL = SQL + " SELECT  " + Chr(13)
        SQL = SQL + " Empresa , " + Chr(13)
        SQL = SQL + " Data , " + Chr(13)
        SQL = SQL + " SUM(CustoTotal) AS Total, " + Chr(13)
        SQL = SQL + " SUM(Quantidade * InicialCm)  / SUM(Quantidade) AS CustoMedio," + Chr(13)
        SQL = SQL + " SUM(Quantidade * InicialCm) AS CMVorDocumento " + Chr(13)
        SQL = SQL + " FROM LivEstMovimento" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SQL = SQL + " AND   Tipo = 'SAIDA.FAT'" + Chr(13)
        SQL = SQL + " AND   Quantidade >0" + Chr(13)
        SQL = SQL + " GROUP BY Empresa,Data"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If OptRel(2).Value = True Then
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContCmvRel" + Chr(13)
        SQL = SQL + " ("
        SQL = SQL + " Empresa        VARCHAR2(2)   ," + Chr(13)
        SQL = SQL + " Data           VARCHAR2(7)   ," + Chr(13)
        SQL = SQL + " Produto        VARCHAR2(7)   ," + Chr(13)
        SQL = SQL + " Quantidade     NUMBER(10,3)  ," + Chr(13)
        SQL = SQL + " Unitario       NUMBER(16,4)  ," + Chr(13)
        SQL = SQL + " Total          NUMBER(16,4)  ," + Chr(13)
        SQL = SQL + " CustoMedio     NUMBER(16,4)  ," + Chr(13)
        SQL = SQL + " CMVorDocumento NUMBER(16,4)   " + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContCmvRel" + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " SELECT  " + Chr(13)
        SQL = SQL + " Empresa , " + Chr(13)
        SQL = SQL + " TO_CHAR(Data,'RRRR/MM') AS Data , " + Chr(13)
        SQL = SQL + " Produto ," + Chr(13)
        SQL = SQL + " SUM(Quantidade) AS Quantidade," + Chr(13)
        SQL = SQL + " SUM(CustoTotal) / SUM(Quantidade) AS Unitario," + Chr(13)
        SQL = SQL + " SUM(CustoTotal) AS Total, " + Chr(13)
        SQL = SQL + " SUM(Quantidade * InicialCm)  / SUM(Quantidade) AS CustoMedio," + Chr(13)
        SQL = SQL + " SUM(Quantidade * InicialCm) AS CMVorDocumento " + Chr(13)
        SQL = SQL + " FROM LivEstMovimento" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SQL = SQL + " AND   Tipo = 'SAIDA.FAT'" + Chr(13)
        SQL = SQL + " AND   Quantidade >0" + Chr(13)
        SQL = SQL + " GROUP BY Empresa,TO_CHAR(Data,'RRRR/MM'),Produto"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    If OptRel(0).Value = True Then Rpt = "ContCmv.Rpt"
    If OptRel(1).Value = True Then Rpt = "ContCmvDat.Rpt"
    If OptRel(2).Value = True Then Rpt = "ContCmvPro.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContCmv.rpt") Then Sql_ContCmv
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContCmvDat.rpt") Then Sql_ContCmvDat
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContCmvPro.rpt") Then Sql_ContCmvPro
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
Private Sub Sql_ContCmv()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContCmvRel.Empresa," + Chr(13)
    SQL = SQL + "     ContCmvRel.Data," + Chr(13)
    SQL = SQL + "     ContCmvRel.Produto," + Chr(13)
    SQL = SQL + "     ContCmvRel.Quantidade," + Chr(13)
    SQL = SQL + "     ContCmvRel.Unitario," + Chr(13)
    SQL = SQL + "     ContCmvRel.Total," + Chr(13)
    SQL = SQL + "     ContCmvRel.CustoMedio," + Chr(13)
    SQL = SQL + "     ContCmvRel.CmvOrDocumento," + Chr(13)
    SQL = SQL + "     CadProduto.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContCmvRel ContCmvRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContCmvRel.Produto = CadProduto.Codigo" + Chr(13)
    SQL = SQL + " AND   ContCmvRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContCmvRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_ContCmvDat()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContCmvRel.Empresa," + Chr(13)
    SQL = SQL + "     ContCmvRel.Data," + Chr(13)
    SQL = SQL + "     ContCmvRel.Total," + Chr(13)
    SQL = SQL + "     ContCmvRel.CmvOrDocumento," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContCmvRel ContCmvRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContCmvRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContCmvRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContCmvRel.Data ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_ContCmvPro()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContCmvRel.Empresa," + Chr(13)
    SQL = SQL + "     ContCmvRel.Data," + Chr(13)
    SQL = SQL + "     ContCmvRel.Produto," + Chr(13)
    SQL = SQL + "     ContCmvRel.Quantidade," + Chr(13)
    SQL = SQL + "     ContCmvRel.Unitario," + Chr(13)
    SQL = SQL + "     ContCmvRel.Total," + Chr(13)
    SQL = SQL + "     ContCmvRel.CustoMedio," + Chr(13)
    SQL = SQL + "     ContCmvRel.CmvOrDocumento," + Chr(13)
    SQL = SQL + "     CadProduto.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContCmvRel ContCmvRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContCmvRel.Produto = CadProduto.Codigo" + Chr(13)
    SQL = SQL + " AND   ContCmvRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContCmvRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContCmvRel.Data ASC," + Chr(13)
    SQL = SQL + "     CadProduto.Nome ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub



