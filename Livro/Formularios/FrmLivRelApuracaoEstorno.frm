VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelApuracaoEstorno 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório de Apuração valores a estornar referente entrada com ICMS a maior"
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
   Icon            =   "FrmLivRelApuracaoEstorno.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin VB.ListBox ListaEmpresa 
      BackColor       =   &H80000018&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3000
      Left            =   6120
      Sorted          =   -1  'True
      TabIndex        =   8
      Top             =   495
      Width           =   2050
   End
   Begin VB.ListBox ListaEmpresaSelecionado 
      BackColor       =   &H80000018&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3000
      Left            =   8610
      Sorted          =   -1  'True
      TabIndex        =   7
      Top             =   495
      Width           =   2050
   End
   Begin VB.CommandButton CmdNenhumEmpresa 
      Height          =   350
      Left            =   8250
      Picture         =   "FrmLivRelApuracaoEstorno.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1695
      Width           =   350
   End
   Begin VB.CommandButton CmdTodosEmpresa 
      Height          =   350
      Left            =   8250
      Picture         =   "FrmLivRelApuracaoEstorno.frx":0894
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1305
      Width           =   350
   End
   Begin Threed.SSFrame SSFrame1 
      Height          =   2100
      Left            =   150
      TabIndex        =   0
      Top             =   4080
      Width           =   4965
      _Version        =   65536
      _ExtentX        =   8758
      _ExtentY        =   3704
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
         Left            =   2670
         MaxLength       =   10
         TabIndex        =   2
         Top             =   1020
         Width           =   600
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   400
         Left            =   120
         TabIndex        =   3
         Top             =   1500
         Width           =   1860
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   400
         Left            =   3120
         TabIndex        =   4
         Top             =   1500
         Width           =   1740
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2280
         Top             =   1500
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
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   330
         TabIndex        =   13
         Top             =   120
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
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   15
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   14
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   17
            Top             =   200
            Width           =   105
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   195
            Left            =   240
            TabIndex        =   16
            Top             =   200
            Width           =   705
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Página :"
         Height          =   195
         Left            =   1350
         TabIndex        =   1
         Top             =   1020
         Width           =   1185
      End
   End
   Begin Threed.SSFrame FraRelatorio 
      Height          =   3795
      Left            =   510
      TabIndex        =   11
      ToolTipText     =   "Duplo click para trocar nomes"
      Top             =   120
      Width           =   4305
      _Version        =   65536
      _ExtentX        =   7594
      _ExtentY        =   6703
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
         Height          =   3200
         Left            =   90
         Sorted          =   -1  'True
         TabIndex        =   12
         Top             =   360
         Width           =   4035
      End
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   2115
      Left            =   7470
      Picture         =   "FrmLivRelApuracaoEstorno.frx":0E1E
      Stretch         =   -1  'True
      Top             =   4020
      Width           =   2205
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "EMPRESAS"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   6120
      TabIndex        =   10
      Top             =   250
      Width           =   2055
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "SELECIONADAS"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   8610
      TabIndex        =   9
      Top             =   250
      Width           =   2055
   End
End
Attribute VB_Name = "FrmLivRelApuracaoEstorno"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
      '******************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    TxtDatMin = MascRet
    '******************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    '******************************************************************************************************************
    Relatorios
    Me.Show
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '******************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '******************************************************************************************************************
    Empresa = TblWorkEmp("Empresa")
    '******************************************************************************************************************
    Screen.MousePointer = 0
    TxtUltPagina = "1"
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivPagina"
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivPagina (Empresa VARCHAR2(2) ,Pagina NUMBER(3))"
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    For A = 1 To 99
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_LivPagina VALUES(" + MSqlStr(MFormat(A, "##")) + "," + MSqlNum("0") + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '*******************************************************
    TxtUltPagina = "1"
    '*******************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    If ArquivExiste(Arq) Then Kill Arq
    Open Arq For Output As #1
    Print #1, Left("Titulo" + Space(40), 40) + "NomedoRpt"
    Print #1, Left("Relatório de Estorno" + Space(40), 40) + "LivEstorno.Rpt"
    Close #1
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
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo + "         " + ListaRelatorio.List(ListaRelatorio.ListIndex)
    TxtUltPagina = "1"
     '*******************************************************
    SQL = "UPDATE  " + "T" + UsuarioCodigo + "_LivPagina  SET Pagina = " + MSqlStr("0")
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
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
Private Sub CmdImpOK_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Seleciona pelo menos uma empresa ...", vbExclamation, "Atenção !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione pelo menos um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128),"
    SQL = SQL + " UltPagina  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        '**************************************************************************************************************
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO,UltPagina)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + ","
        SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ","
        SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
        AbreTabela.SqlSELECT (SQL)
        '**************************************************************************************************************
    Next A
    '******************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivEstornoRel"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEstornoRel AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " DocumentoData," + Chr(13)
    SQL = SQL + " Documento," + Chr(13)
    SQL = SQL + " Fornecedor," + Chr(13)
    SQL = SQL + " SUM (BaseIcms) AS BaseIcms," + Chr(13)
    SQL = SQL + " MAX(Aliquota) AS Aliquota ," + Chr(13)
    SQL = SQL + " SUM (IcmsNota) AS IcmsNota ," + Chr(13)
    SQL = SQL + " MAX(AliqEstado) AS AliqEstado ," + Chr(13)
    SQL = SQL + " SUM (IcmsEstado) AS IcmsEstado ," + Chr(13)
    SQL = SQL + " SUM (Estorno) AS Estorno" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       G.Empresa," + Chr(13)
    SQL = SQL + "       G.Registro," + Chr(13)
    SQL = SQL + "       G.Data    ," + Chr(13)
    SQL = SQL + "       G.DocumentoData ," + Chr(13)
    SQL = SQL + "       G.Documento ," + Chr(13)
    SQL = SQL + "       G.DocumentoEmitente AS Fornecedor ," + Chr(13)
    SQL = SQL + "       C.Referencia, " + Chr(13)
    SQL = SQL + "       I.BaseIcms ," + Chr(13)
    SQL = SQL + "       I.Icms AS Aliquota ," + Chr(13)
    SQL = SQL + "       I.BaseIcms * I.Icms / 100 AS IcmsNota ," + Chr(13)
    SQL = SQL + "       TO_NUMBER(I.Decreto) / 100 AS AliqEstado ," + Chr(13)
    SQL = SQL + "       I.BaseIcms * (TO_NUMBER(I.Decreto) / 100) / 100 AS IcmsEstado," + Chr(13)
    SQL = SQL + "       CASE WHEN  I.BaseIcms * (TO_NUMBER(I.Decreto) /100) / 100  < I.BaseIcms * I.Icms / 100 THEN" + Chr(13)
    SQL = SQL + "             (I.BaseIcms * I.Icms / 100) - (I.BaseIcms * (TO_NUMBER(I.Decreto) / 100) / 100)" + Chr(13)
    SQL = SQL + "       ELSE" + Chr(13)
    SQL = SQL + "             0" + Chr(13)
    SQL = SQL + "       END AS Estorno" + Chr(13)
    SQL = SQL + "       FROM EstGems G,EstGemsItem I, CadProduto C" + Chr(13)
    SQL = SQL + "       WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "      " + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
    SQL = SQL + "      " + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.EmpresaEntrada") + Chr(13)
    SQL = SQL + "       AND   G.TipoGems = '1'" + Chr(13)
    SQL = SQL + "       AND   C.Codigo = I.Produto " + Chr(13)
    SQL = SQL + "       AND   G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "       AND   G.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X' )" + Chr(13)
    SQL = SQL + "       AND   G.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + "       AND   G.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + " )" + Chr(13)
    'SQL = SQL + "       AND   I.Icms <> TO_NUMBER(I.Decreto) / 100 " + Chr(13)
    SQL = SQL + "       AND   (TO_NUMBER(I.Decreto) / 100 >= 7 OR TO_NUMBER(I.Decreto) / 100 = 0)" + Chr(13)
    SQL = SQL + "       AND   DECODE(I.Reducao,0,I.Icms,i.icms-Round((I.icms*I.Reducao/100),2)) > (TO_NUMBER(I.Decreto) / 100)" + Chr(13)
    '******************************************************************************************************************
    SQL = SQL + "       AND   I.Cfop NOT IN ('1407','1202')" + Chr(13)
    '******************************************************************************************************************
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Referencia, " + Chr(13)
    SQL = SQL + " Data    ," + Chr(13)
    SQL = SQL + " DocumentoData ," + Chr(13)
    SQL = SQL + " Documento ," + Chr(13)
    SQL = SQL + " Fornecedor"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "LivEstorno.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEstorno.rpt") Then Sql_LivEstorno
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
Private Sub Sql_LivEstorno()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     LivEstornoRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEstornoRel.Registro," + Chr(13)
    SQL = SQL + "     LivEstornoRel.Data," + Chr(13)
    SQL = SQL + "     LivEstornoRel.DocumentoData," + Chr(13)
    SQL = SQL + "     LivEstornoRel.Documento," + Chr(13)
    SQL = SQL + "     LivEstornoRel.Fornecedor," + Chr(13)
    SQL = SQL + "     LivEstornoRel.BaseIcms," + Chr(13)
    SQL = SQL + "     LivEstornoRel.Aliquota," + Chr(13)
    SQL = SQL + "     LivEstornoRel.IcmsNota," + Chr(13)
    SQL = SQL + "     LivEstornoRel.AliqEstado," + Chr(13)
    SQL = SQL + "     LivEstornoRel.IcmsEstado," + Chr(13)
    SQL = SQL + "     LivEstornoRel.Estorno," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CadFornecedor.Nome," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadProduto.Nome," + Chr(13)
    SQL = SQL + "     CadProduto.Referencia," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEstornoRel LivEstornoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEstornoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEstornoRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEstornoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivEstornoRel.Referencia = CadProduto.Referencia" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEstornoRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     LivEstornoRel.Data ASC," + Chr(13)
    SQL = SQL + "     LivEstornoRel.DocumentoData ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

