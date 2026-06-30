VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelFatComp 
   Caption         =   "Relatório de Faturamento x Compras"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11475
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivRelFatComp.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   -30
      Width           =   11415
      Begin VB.CheckBox ChkTodosEntradas 
         Height          =   225
         Left            =   7290
         TabIndex        =   15
         Top             =   330
         Width           =   225
      End
      Begin VB.CheckBox ChkTodosSaidas 
         Height          =   225
         Left            =   3300
         TabIndex        =   14
         Top             =   330
         Width           =   225
      End
      Begin VB.ListBox ListaEmpresa 
         BackColor       =   &H80000018&
         Height          =   3660
         Left            =   90
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   12
         Top             =   600
         Width           =   3180
      End
      Begin VB.ListBox ListaEntrada 
         BackColor       =   &H80000018&
         Height          =   3660
         Left            =   7260
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   9
         Top             =   600
         Width           =   4000
      End
      Begin VB.ListBox ListaSaida 
         BackColor       =   &H80000018&
         Height          =   3660
         Left            =   3270
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   8
         Top             =   600
         Width           =   4000
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   795
         Left            =   6150
         TabIndex        =   1
         ToolTipText     =   "Sair"
         Top             =   5430
         Width           =   3600
         _Version        =   65536
         _ExtentX        =   6350
         _ExtentY        =   1411
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelFatComp.frx":030A
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   795
         Left            =   1260
         TabIndex        =   2
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5430
         Width           =   3600
         _Version        =   65536
         _ExtentX        =   6350
         _ExtentY        =   1411
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelFatComp.frx":0624
      End
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   3510
         TabIndex        =   3
         Top             =   4620
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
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
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   5
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   4
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   7
            Top             =   200
            Width           =   105
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   195
            Left            =   240
            TabIndex        =   6
            Top             =   210
            Width           =   705
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   180
         Top             =   4740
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
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   150
         TabIndex        =   13
         Top             =   330
         Width           =   3080
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "ENTRADAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   7300
         TabIndex        =   11
         Top             =   330
         Width           =   3900
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "SAÍDAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   3330
         TabIndex        =   10
         Top             =   330
         Width           =   3900
      End
   End
End
Attribute VB_Name = "FrmLivRelFatComp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    '******************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
   '******************************************************************************************************************
    TxtDatMin = "01/01/" + Format(TblWorkEmp("Data"), "YYYY")
    TxtDatMax = MDataUlt(TblWorkEmp("Data"))
    '******************************************************************************************************************
    ListaEmpresa.Clear
    ListaSaida.Clear
    ListaEntrada.Clear
    '******************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
          ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    Me.Show
    TxtDatMin.SetFocus
End Sub
'*********************************************************************************************************************************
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
    Filtrar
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
    Filtrar
End Sub
Private Sub ChkTodosSaidas_Click()
    If ChkTodosSaidas.Value = 0 Then
        For A = 0 To ListaSaida.ListCount - 1
            ListaSaida.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaSaida.ListCount - 1
            ListaSaida.Selected(A) = True
        Next A
    End If
    ListaSaida.TopIndex = 0
    ListaSaida.ListIndex = -1
End Sub
Private Sub ChkTodosEntradas_Click()
    If ChkTodosEntradas.Value = 0 Then
        For A = 0 To ListaEntrada.ListCount - 1
            ListaEntrada.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaEntrada.ListCount - 1
            ListaEntrada.Selected(A) = True
        Next A
    End If
    ListaEntrada.TopIndex = 0
    ListaEntrada.ListIndex = -1
End Sub
Private Sub ListaEmpresa_Click()
    ListaSaida.Clear
    ListaEntrada.Clear
    Filtrar
End Sub
Private Sub Filtrar()
    If PLstCount(ListaEmpresa) = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtDatMin = "" Or TxtDatMax = "" Then
        MsgBox "Verifique datas sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtDatMin.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaSaida.Clear
    ListaEntrada.Clear
    '****************************************************************************************************************************
    SQL = " SELECT F.Cfop,L.Nome" + Chr(13)
    SQL = SQL + " FROM VendaPedido V,LivCfop L,VendaPedidoFiscais F" + Chr(13)
    SQL = SQL + " WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + " AND F.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + " AND V.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + " AND V.EntSai = " + MSqlStr("S") + Chr(13)
    SQL = SQL + " AND V.Cfop <> " + MSqlStr("5929") + Chr(13)
    SQL = SQL + " GROUP BY F.Cfop,L.Nome" + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT F.Cfop,L.Nome" + Chr(13)
    SQL = SQL + " FROM VendaEcf V,LivCfop L,VendaEcfFiscais F" + Chr(13)
    SQL = SQL + " WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + " AND   F.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + " AND V.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + " GROUP BY F.Cfop,L.Nome" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            ListaSaida.AddItem (TblCons("Cfop") + "-" + TblCons("Nome"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT F.Cfop,L.Nome" + Chr(13)
    SQL = SQL + " FROM EstGems G,LivCfop L,EstGemsFiscais F" + Chr(13)
    SQL = SQL + " WHERE G.Registro = F.Registro" + Chr(13)
    SQL = SQL + " AND F.Cfop = L.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + " AND G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + " AND G.TipoGems = " + MSqlStr("1") + Chr(13)
    SQL = SQL + " AND F.Cfop > " + MSqlStr("0000") + Chr(13)
    SQL = SQL + " GROUP BY F.Cfop,L.Nome" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            ListaEntrada.AddItem (TblCons("Cfop") + "-" + TblCons("Nome"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '******************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    If PLstCount(ListaEmpresa) = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtDatMin = "" Or TxtDatMax = "" Then
        MsgBox "Verifique datas sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtDatMin.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If PLstCount(ListaSaida) = 0 Then
        MsgBox UCase("Selecione pelo um Cfop de Saida"), vbCritical, "Atenção   !!!"
        ListaSaida.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If PLstCount(ListaEntrada) = 0 Then
        MsgBox UCase("Selecione pelo um Cfop de Entrada"), vbCritical, "Atenção   !!!"
        ListaEntrada.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivFatCompRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivFatCompRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " Data          VARCHAR2(7)   ," + Chr(13)
    SQL = SQL + " Saida         NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " Entrada       NUMBER(16,4)   " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivFatCompRel" + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa, Data, SUM(Saida) AS Saida,SUM(Entrada) AS Entrada" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT TO_CHAR(V.DataPedido,'MM/RRRR') AS Data,SUM(F.IcmsBase + F.IcmsSt + F.IcmsIsento + F.IcmsOutras + F.IpiCredito) AS Saida,0 AS Entrada" + Chr(13)
    SQL = SQL + "       FROM VendaPedido V,VendaPedidoFiscais F" + Chr(13)
    SQL = SQL + "       WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaSaida, 4, "L", True, "F.Cfop") + Chr(13)
    SQL = SQL + "       AND V.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "       AND V.EntSai = " + MSqlStr("S") + Chr(13)
    SQL = SQL + "       AND V.CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + "       AND V.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + "       GROUP BY TO_CHAR(V.DataPedido,'MM/RRRR') " + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
   'SQL = SQL + "       SELECT TO_CHAR(V.Data,'MM/RRRR') AS Data,SUM(F.IcmsBase + F.IcmsSt + F.IcmsIsento + F.IcmsOutras + F.IpiCredito) AS Saida,0 AS Entrada" + Chr(13)
    SQL = SQL + "       SELECT TO_CHAR(V.Data,'MM/RRRR') AS Data,SUM(F.IcmsBase + F.IcmsIsento + F.IcmsOutras + F.IpiCredito) AS Saida,0 AS Entrada" + Chr(13)
    SQL = SQL + "       FROM VendaEcf v,VendaEcfFiscais F" + Chr(13)
    SQL = SQL + "       WHERE V.Registro = F.Registro" + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaSaida, 4, "L", True, "F.Cfop") + Chr(13)
    SQL = SQL + "       AND V.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "       GROUP BY TO_CHAR(V.Data,'MM/RRRR') " + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT TO_CHAR(G.Data,'MM/RRRR') AS Data,0 AS Saida,SUM(F.IcmsBase + F.IcmsSt + F.IcmsIsento + F.IcmsOutras + F.IpiCredito)  AS Entrada" + Chr(13)
    SQL = SQL + "       FROM EstGems G,EstGemsFiscais F" + Chr(13)
    SQL = SQL + "       WHERE G.Registro = F.Registro" + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
    SQL = SQL + "       " + PLstSel("A", ListaEntrada, 4, "L", True, "F.Cfop") + Chr(13)
    SQL = SQL + "       AND G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "       AND G.TipoGems = " + MSqlStr("1") + Chr(13)
    SQL = SQL + "       GROUP BY TO_CHAR(G.Data,'MM/RRRR') " + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + " GROUP BY Data" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = "Relatório de Fatutamento X Compras"
    '****************************************************************************************************************************
    Rpt = "LivFatCompRel.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivFatCompRel.rpt") Then
        '************************************************************************************************************************
        Sql_LivFatCompRel
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivFatCompRel()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivFatCompRel.Data," + Chr(13)
    SQL = SQL + "     LivFatCompRel.Saida," + Chr(13)
    SQL = SQL + "     LivFatCompRel.Entrada," + Chr(13)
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
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivFatComPRel LivFatComPRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivFatComPRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivFatComPRel.Data ASC" + Chr(13)
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub




