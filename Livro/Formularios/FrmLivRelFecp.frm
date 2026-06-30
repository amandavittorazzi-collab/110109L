VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUPROGRESS.OCX"
Begin VB.Form FrmLivRelFecp 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "FECP - Fundo de Erradicação e Combate a Pobreza"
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
   Icon            =   "FrmLivRelFecp.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin VB.PictureBox CmdTodosEmpresa 
      BackColor       =   &H8000000D&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   300
      Left            =   8520
      Picture         =   "FrmLivRelFecp.frx":030A
      ScaleHeight     =   300
      ScaleWidth      =   300
      TabIndex        =   5
      ToolTipText     =   "Selecionar Todos"
      Top             =   1560
      Width           =   300
   End
   Begin VB.PictureBox CmdNenhumEmpresa 
      BackColor       =   &H8000000D&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      Height          =   300
      Left            =   8520
      Picture         =   "FrmLivRelFecp.frx":04D4
      ScaleHeight     =   300
      ScaleWidth      =   300
      TabIndex        =   6
      ToolTipText     =   "RemoverTodos da Seleção"
      Top             =   1920
      Width           =   300
   End
   Begin VB.ListBox ListaEmpresa 
      BackColor       =   &H80000018&
      Height          =   3000
      Left            =   6120
      Sorted          =   -1  'True
      TabIndex        =   4
      Top             =   600
      Width           =   2050
   End
   Begin VB.ListBox ListaEmpresaSelecionado 
      BackColor       =   &H80000018&
      Height          =   3000
      Left            =   9120
      Sorted          =   -1  'True
      TabIndex        =   8
      Top             =   600
      Width           =   2050
   End
   Begin Threed.SSFrame SSFrame1 
      Height          =   2100
      Left            =   6120
      TabIndex        =   9
      Top             =   4080
      Width           =   5070
      _Version        =   65536
      _ExtentX        =   8943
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
      Alignment       =   1
      Font3D          =   400
      ShadowStyle     =   16964
      MousePointer    =   1
      Enabled         =   -1  'True
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   150
         Top             =   1080
         Visible         =   0   'False
         Width           =   4650
         _ExtentX        =   8202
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
         Picture         =   "FrmLivRelFecp.frx":069E
         FillStyle       =   1
         CaptionStyle    =   1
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
         Height          =   285
         Left            =   1380
         MaxLength       =   10
         TabIndex        =   11
         Top             =   300
         Width           =   1200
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
         Height          =   285
         Left            =   2790
         MaxLength       =   10
         TabIndex        =   13
         Top             =   300
         Width           =   1200
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   400
         Left            =   120
         TabIndex        =   14
         Top             =   1500
         Width           =   1860
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   400
         Left            =   3120
         TabIndex        =   15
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
         Left            =   870
         TabIndex        =   10
         Top             =   300
         Width           =   435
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
         Left            =   2640
         TabIndex        =   12
         Top             =   300
         Width           =   120
      End
   End
   Begin Threed.SSFrame FraRelatorio 
      Height          =   3225
      Left            =   500
      TabIndex        =   0
      Top             =   300
      Width           =   5000
      _Version        =   65536
      _ExtentX        =   8819
      _ExtentY        =   5689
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
      Begin VB.OptionButton OptRel 
         Caption         =   "FECP Resumo Sintético por CFOP"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   375
         Index           =   1
         Left            =   600
         TabIndex        =   2
         Top             =   1800
         Value           =   -1  'True
         Width           =   4000
      End
      Begin VB.OptionButton OptRel 
         Caption         =   "FECP Resumo Analítico  por Aliquota e CFOP"
         Height          =   375
         Index           =   0
         Left            =   600
         TabIndex        =   1
         Top             =   600
         Width           =   4000
      End
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "EMPRESAS"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   6120
      TabIndex        =   3
      Top             =   360
      Width           =   2055
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "SELECIONADAS"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   9120
      TabIndex        =   7
      Top             =   360
      Width           =   2055
   End
End
Attribute VB_Name = "FrmLivRelFecp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    '******************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
   '******************************************************************************************************************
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
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Seleciona pelo menos uma empresa ...", vbExclamation, "Atenção !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    '******************************************************************************************************************
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: DatMin = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: DatMax = MascRetSql
    '******************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivFecpEntradaRel"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivFecpEntradaSintRel"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivFecpSaidaRel"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivFecpSaidaSintRel"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivFecpTotRel"
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivFecpEntradaRel AS" + Chr(13)
    SQL = SQL + " SELECT G.Empresa," + Chr(13)
    SQL = SQL + "        SUM(I.BaseIcms) AS BaseIcms," + Chr(13)
    SQL = SQL + "        I.Cfop," + Chr(13)
    SQL = SQL + "        I.Icms," + Chr(13)
    SQL = SQL + "        2 AS Aliquota_Fecp," + Chr(13)
    SQL = SQL + "        SUM(I.Fecp) AS Deducao" + Chr(13)
    SQL = SQL + "   FROM EstGems     G," + Chr(13)
    SQL = SQL + "        EstGemsItem I" + Chr(13)
    SQL = SQL + "  WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "    AND G.Data BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + "    AND  NVL(I.Fecp,0) > 0" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
    SQL = SQL + "    AND G.Tipomovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + " GROUP BY I.Cfop," + Chr(13)
    SQL = SQL + "          I.Icms," + Chr(13)
    SQL = SQL + "          ROUND(DECODE(I.BaseIcms,0,0,I.Fecp/I.BaseIcms*100),2)," + Chr(13)
    SQL = SQL + "          G.Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivFecpEntradaSintRel AS" + Chr(13)
    SQL = SQL + " SELECT G.Empresa," + Chr(13)
    SQL = SQL + "        SUM(I.BaseIcms) AS BaseIcms," + Chr(13)
    SQL = SQL + "        I.Cfop," + Chr(13)
    SQL = SQL + "        I.Icms," + Chr(13)
    SQL = SQL + "        SUM(I.Fecp) AS Deducao" + Chr(13)
    SQL = SQL + "   FROM EstGems     G," + Chr(13)
    SQL = SQL + "        EstGemsItem I" + Chr(13)
    SQL = SQL + "  WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "    AND G.Data BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + "    AND NVL(I.Fecp,0) > 0" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
    SQL = SQL + "    AND G.TipoMovimento IN" + Chr(13)
    SQL = SQL + "       (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + " GROUP BY I.Cfop," + Chr(13)
    SQL = SQL + "          I.Icms," + Chr(13)
    SQL = SQL + "          G.Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivFecpSaidaRel AS" + Chr(13)
    SQL = SQL + " SELECT A.Empresa," + Chr(13)
    SQL = SQL + "        SUM(A.BaseIcms) AS BaseIcms," + Chr(13)
    SQL = SQL + "        A.Icms," + Chr(13)
    SQL = SQL + "        A.Cfop," + Chr(13)
    SQL = SQL + "        A.Aliquota_Fecp," + Chr(13)
    SQL = SQL + "        SUM (A.Deducao) AS Deducao"
    SQL = SQL + "    FROM (SELECT V.Empresa," + Chr(13)
    SQL = SQL + "                 SUM(I.BaseIcms) AS BaseIcms," + Chr(13)
    SQL = SQL + "                 I.Icms," + Chr(13)
    SQL = SQL + "                 I.Cfop," + Chr(13)
    SQL = SQL + "                 2 AS Aliquota_Fecp," + Chr(13)
    SQL = SQL + "                 SUM(I.Fecp) AS Deducao" + Chr(13)
    SQL = SQL + "             FROM VendaPedido     V," + Chr(13)
    SQL = SQL + "                  VendaPedidoItem I" + Chr(13)
    SQL = SQL + "            WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "              AND V.DataPedido BETWEEN " + DatMin + " And " + DatMax + Chr(13)
    SQL = SQL + "              AND V.EntSai = 'S'" + Chr(13)
    SQL = SQL + "              AND V.Tipomovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "              AND (SUBSTR(I.Cst,2) IN ('00', '20')" + Chr(13)
    SQL = SQL + "               OR SUBSTR(I.Cst,2) IN ('10', '70') AND SUBSTR(I.Cfop,2) = '411')" + Chr(13)
    SQL = SQL + "              AND NVL(I.Fecp,0) > 0" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
    SQL = SQL + "              AND V.TipoMovimento IN" + Chr(13)
    SQL = SQL + "                 (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "            GROUP BY I.Cfop," + Chr(13)
    SQL = SQL + "                     I.Icms," + Chr(13)
    SQL = SQL + "                     ROUND(DECODE(I.BaseIcms,0,0,I.Fecp/I.BaseIcms*100),2)," + Chr(13)
    SQL = SQL + "                     V.Empresa" + Chr(13)
    SQL = SQL + "            UNION" + Chr(13)
    SQL = SQL + "            SELECT V.Empresa," + Chr(13)
    SQL = SQL + "                   SUM(I.Total) AS BaseIcms," + Chr(13)
    SQL = SQL + "                   I.Aliquota AS Icms," + Chr(13)
    SQL = SQL + "                   I.Cfop," + Chr(13)
    SQL = SQL + "                 2 AS Aliquota_Fecp," + Chr(13)
    SQL = SQL + "                   SUM(NVL(I.Valor_FCP,0)) AS Deducao" + Chr(13)
    SQL = SQL + "              FROM VendaEcf          V," + Chr(13)
    SQL = SQL + "                   VendaEcfCupomItem I" + Chr(13)
    SQL = SQL + "             WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "               AND V.Data BETWEEN " + DatMin + " And " + DatMax + Chr(13)
    SQL = SQL + "               AND NVL(I.Valor_Fcp,0) > 0" + Chr(13)
    SQL = SQL + "             " + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
    SQL = SQL + "             GROUP BY I.Cfop," + Chr(13)
    SQL = SQL + "                      I.Aliquota," + Chr(13)
    SQL = SQL + "                     ROUND(DECODE(I.Total,0,0,I.Valor_Fcp/I.Total*100),2)," + Chr(13)
    SQL = SQL + "                      V.Empresa) A" + Chr(13)
    SQL = SQL + "    GROUP BY Icms," + Chr(13)
    SQL = SQL + "            A.Cfop," + Chr(13)
    SQL = SQL + "            A.Aliquota_Fecp," + Chr(13)
    SQL = SQL + "            A.Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivFecpSaidaSintRel AS" + Chr(13)
    SQL = SQL + " SELECT A.Empresa," + Chr(13)
    SQL = SQL + "        SUM(A.BaseIcms) AS BaseIcms," + Chr(13)
    SQL = SQL + "        A.Icms," + Chr(13)
    SQL = SQL + "        A.Cfop," + Chr(13)
    SQL = SQL + "        SUM (A.Deducao) AS Deducao"
    SQL = SQL + "    FROM (SELECT V.Empresa," + Chr(13)
    SQL = SQL + "                 SUM(I.BaseIcms) AS BaseIcms," + Chr(13)
    SQL = SQL + "                 I.Icms," + Chr(13)
    SQL = SQL + "                 I.Cfop," + Chr(13)
    SQL = SQL + "                 SUM(I.Fecp) AS Deducao" + Chr(13)
    SQL = SQL + "             FROM VendaPedido     V," + Chr(13)
    SQL = SQL + "                  VendaPedidoItem I" + Chr(13)
    SQL = SQL + "            WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "              AND V.DataPedido BETWEEN " + DatMin + " And " + DatMax + Chr(13)
    SQL = SQL + "              AND V.EntSai = 'S'" + Chr(13)
    SQL = SQL + "              AND V.Tipomovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "              AND (SUBSTR(I.Cst,2) IN ('00', '20')" + Chr(13)
    SQL = SQL + "               OR SUBSTR(I.Cst,2) IN ('10', '70') AND SUBSTR(I.Cfop,2) = '411')" + Chr(13)
    SQL = SQL + "              AND NVL(I.Fecp,0) > 0" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
    SQL = SQL + "              AND V.TipoMovimento IN" + Chr(13)
    SQL = SQL + "                 (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "            GROUP BY I.Cfop," + Chr(13)
    SQL = SQL + "                     I.Icms," + Chr(13)
    SQL = SQL + "                     V.Empresa" + Chr(13)
    SQL = SQL + "            UNION" + Chr(13)
    SQL = SQL + "            SELECT V.Empresa," + Chr(13)
    SQL = SQL + "                   SUM(I.Total) AS BaseIcms," + Chr(13)
    SQL = SQL + "                   I.Aliquota AS Icms," + Chr(13)
    SQL = SQL + "                   I.Cfop," + Chr(13)
    SQL = SQL + "                   SUM(NVL(I.Valor_FCP,0)) AS Deducao" + Chr(13)
    SQL = SQL + "              FROM VendaEcf          V," + Chr(13)
    SQL = SQL + "                   VendaEcfCupomItem I" + Chr(13)
    SQL = SQL + "             WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "               AND V.Data BETWEEN " + DatMin + " And " + DatMax + Chr(13)
    SQL = SQL + "               AND NVL(I.Valor_Fcp,0) > 0" + Chr(13)
    SQL = SQL + "             " + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
    SQL = SQL + "             GROUP BY I.Cfop," + Chr(13)
    SQL = SQL + "                      I.Aliquota," + Chr(13)
    SQL = SQL + "                      V.Empresa) A" + Chr(13)
    SQL = SQL + "    GROUP BY A.Icms," + Chr(13)
    SQL = SQL + "             A.Cfop," + Chr(13)
    SQL = SQL + "             A.Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivFecpTotRel AS" + Chr(13)
    SQL = SQL + " SELECT SUM(B.DeducaoSai - A.DeducaoEnt) AS ValorFECP," + Chr(13)
    SQL = SQL + "        A.Empresa" + Chr(13)
    SQL = SQL + " FROM   (" + Chr(13)
    SQL = SQL + "         SELECT SUM(I.Fecp) AS DeducaoEnt," + Chr(13)
    SQL = SQL + "                G.Empresa" + Chr(13)
    SQL = SQL + "         FROM EstGems     G," + Chr(13)
    SQL = SQL + "              EstGemsItem I" + Chr(13)
    SQL = SQL + "         WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "         AND   G.Data BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + "         AND   G.Tipomovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "         AND   NVL(I.Fecp,0) > 0" + Chr(13)
    SQL = SQL + "        " + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
    SQL = SQL + "         GROUP BY G.Empresa" + Chr(13)
    SQL = SQL + "        ) A," + Chr(13)
    SQL = SQL + "        (" + Chr(13)
    SQL = SQL + "         SELECT SUM(C.DeducaoSai) AS DeducaoSai," + Chr(13)
    SQL = SQL + "                C.EMPRESA" + Chr(13)
    SQL = SQL + "         FROM (" + Chr(13)
    SQL = SQL + "               SELECT SUM(I.Fecp) AS DeducaoSai," + Chr(13)
    SQL = SQL + "               V.Empresa" + Chr(13)
    SQL = SQL + "               FROM VendaPedido     V," + Chr(13)
    SQL = SQL + "                   VendaPedidoItem I" + Chr(13)
    SQL = SQL + "               WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "               AND   V.DataPedido BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + "               AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + "               AND   V.Tipomovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "               AND   (SUBSTR(I.Cst,2) IN ('00', '20')" + Chr(13)
    SQL = SQL + "               OR    SUBSTR(I.Cst,2) IN ('10', '70') AND SUBSTR(I.Cfop,2) = '411')" + Chr(13)
    SQL = SQL + "               AND   NVL(I.Fecp,0) > 0" + Chr(13)
    SQL = SQL + "              " + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
    SQL = SQL + "               GROUP BY V.Empresa" + Chr(13)
    SQL = SQL + "               UNION" + Chr(13)
    SQL = SQL + "               SELECT SUM(NVL(I.Valor_FCP,0)) AS DeducaoSai," + Chr(13)
    SQL = SQL + "                      V.Empresa" + Chr(13)
    SQL = SQL + "               FROM   VendaEcf        V," + Chr(13)
    SQL = SQL + "                      VendaEcfCupomItem I" + Chr(13)
    SQL = SQL + "               WHERE  V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "               AND    V.Data BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + "               AND    NVL(I.Valor_Fcp,0) > 0" + Chr(13)
    SQL = SQL + "              " + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
    SQL = SQL + "               GROUP BY V.Empresa" + Chr(13)
    SQL = SQL + "              ) C" + Chr(13)
    SQL = SQL + "         GROUP BY C.Empresa" + Chr(13)
    SQL = SQL + "        ) B" + Chr(13)
    SQL = SQL + " WHERE A.Empresa = B.Empresa" + Chr(13)
    SQL = SQL + " GROUP BY A.Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = " ALTER TABLE  " + "T" + UsuarioCodigo + "_LivFecpTotRel ADD BaseCalculo NUMERIC(16,4)"
        AbreTabela.SqlSELECT (SQL)
    Else
        SQL = " ALTER TABLE  " + "T" + UsuarioCodigo + "_LivFecpTotRel ADD (BaseCalculo NUMBER(16,4))"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT SUM(BaseIcms) AS BaseIcmsEntrada" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivFecpEntradaRel" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    BaseIcmsEntrada = MVal(TblCons("BaseIcmsEntrada"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(BaseIcms) AS BaseIcmsSaida" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivFecpSaidaRel" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    BaseIcmsSaida = MVal(TblCons("BaseIcmsSaida"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivFecpTotRel SET" + Chr(13)
    SQL = SQL + " BaseCalculo = " + MSqlNum(BaseIcmsSaida - BaseIcmsEntrada)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    
    
'    SQL = " DELETE " + "T" + UsuarioCodigo + "_LivFecpEntradaSintRel" + Chr(13)
'    SQL = SQL + " WHERE Deducao = 0"
'    AbreTabela.SqlSELECT (SQL)
'    '****************************************************************************************************************************
'    SQL = " DELETE " + "T" + UsuarioCodigo + "_LivFecpSaidaSintRel" + Chr(13)
'    SQL = SQL + " WHERE Deducao = 0"
'    AbreTabela.SqlSELECT (SQL)
'    '****************************************************************************************************************************
'    SQL = " DELETE  " + "T" + UsuarioCodigo + "_LivFecpTotRel" + Chr(13)
'    SQL = SQL + " WHERE ValorFECP = 0"
'    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    If OptRel(0).Value = True Then Rpt = "LivFecp.Rpt"
    If OptRel(1).Value = True Then Rpt = "LivFecpSint.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivFecp.rpt") Then Sql_LivFecp
    If UCase(Rpt) = UCase("LivFecpSint.rpt") Then Sql_LivFecpSint
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivFecp.rpt") Then
       '*************************************************************************************************************************
       RptSub = "LivFecpEnt.rpt"
       Imprimir.SubreportToChange = RptSub
       If UCase(RptSub) = UCase("LivFecpEnt.rpt") Then Sql_LivFecp_LivFecpEnt
       Imprimir.SQLQuery = SQL
       Imprimir.SubreportToChange = ""
       '*************************************************************************************************************************
       RptSub = "LivFecpSai.rpt"
       Imprimir.SubreportToChange = RptSub
       If UCase(RptSub) = UCase("LivFecpSai.rpt") Then Sql_LivFecp_LivFecpSai
       Imprimir.SQLQuery = SQL
       Imprimir.SubreportToChange = ""
       '*************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivFecpSint.rpt") Then
       '*************************************************************************************************************************
       RptSub = "LivFecpEnt.rpt"
       Imprimir.SubreportToChange = RptSub
       If UCase(RptSub) = UCase("LivFecpEnt.rpt") Then Sql_LivFecpSint_LivFecpEnt
       Imprimir.SQLQuery = SQL
       Imprimir.SubreportToChange = ""
       '*************************************************************************************************************************
       RptSub = "LivFecpSai.rpt"
       Imprimir.SubreportToChange = RptSub
       If UCase(RptSub) = UCase("LivFecpSai.rpt") Then Sql_LivFecpSint_LivFecpSai
       Imprimir.SQLQuery = SQL
       Imprimir.SubreportToChange = ""
       '*************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    
    
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivFecp()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivFecpTotRel.ValorFecp," + Chr(13)
    SQL = SQL + "     LivFecpTotRel.BaseCalculo," + Chr(13)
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
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivFecpTotRel LivFecpTotRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivFecpTotRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivFecpTotRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
End Sub
Private Sub Sql_LivFecp_LivFecpEnt()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.BaseIcms," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Icms," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Aliquota_Fecp," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Deducao" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivFecpEntradaRel LivFecpEntradaRel" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Cfop ASC," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Icms ASC," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Aliquota_Fecp ASC" + Chr(13)
End Sub
Private Sub Sql_LivFecp_LivFecpSai()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.BaseIcms," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Icms," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Aliquota_Fecp," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Deducao" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivFecpSaidaRel LivFecpSaidaRel" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Cfop ASC," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Icms ASC," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Aliquota_Fecp ASC" + Chr(13)
End Sub
Private Sub Sql_LivFecpSint()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivFecpTotRel.ValorFecp," + Chr(13)
    SQL = SQL + "     LivFecpTotRel.BaseCalculo," + Chr(13)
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
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivFecpTotRel LivFecpTotRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivFecpTotRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivFecpTotRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
End Sub
Private Sub Sql_LivFecpSint_LivFecpEnt()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.BaseIcms," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Icms," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Aliquota_Fecp," + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Deducao" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivFecpEntradaRel LivFecpEntradaRel" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivFecpEntradaRel.Cfop ASC" + Chr(13)
End Sub
Private Sub Sql_LivFecpSint_LivFecpSai()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.BaseIcms," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Icms," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Aliquota_Fecp," + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Deducao" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivFecpSaidaRel LivFecpSaidaRel" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivFecpSaidaRel.Cfop ASC" + Chr(13)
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
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

