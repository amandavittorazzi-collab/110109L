VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelProdutos 
   Caption         =   "Relatório de Produtos Movimentados"
   ClientHeight    =   6420
   ClientLeft      =   60
   ClientTop       =   405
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
   Icon            =   "FrmLivRelProdutos.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6405
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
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
         Height          =   1740
         Left            =   400
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   11
         Top             =   435
         Width           =   5000
      End
      Begin VB.CheckBox ChkOpcao 
         Caption         =   "Pdv (VENDAECF)"
         Height          =   315
         Index           =   2
         Left            =   400
         TabIndex        =   3
         Top             =   3510
         Value           =   1  'Checked
         Width           =   2475
      End
      Begin VB.CheckBox ChkOpcao 
         Caption         =   "Saídas (VENDAPEDIDO)"
         Height          =   315
         Index           =   1
         Left            =   400
         TabIndex        =   2
         Top             =   3090
         Value           =   1  'Checked
         Width           =   2475
      End
      Begin VB.CheckBox ChkOpcao 
         Caption         =   "Entradas (GEMS)"
         Height          =   315
         Index           =   0
         Left            =   400
         TabIndex        =   1
         Top             =   2640
         Value           =   1  'Checked
         Width           =   2475
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   800
         Left            =   180
         Picture         =   "FrmLivRelProdutos.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5400
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   800
         Left            =   6240
         Picture         =   "FrmLivRelProdutos.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5340
         Width           =   5000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5370
         Top             =   5580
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
         Height          =   990
         Left            =   210
         TabIndex        =   4
         Top             =   4110
         Width           =   11000
         _Version        =   65536
         _ExtentX        =   19403
         _ExtentY        =   1746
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
            Height          =   315
            Left            =   6120
            MaxLength       =   10
            TabIndex        =   8
            Top             =   330
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3510
            MaxLength       =   10
            TabIndex        =   6
            Top             =   330
            Width           =   1400
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   5400
            TabIndex        =   7
            Top             =   330
            Width           =   120
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   210
            Left            =   2220
            TabIndex        =   5
            Top             =   330
            Width           =   675
         End
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   400
         TabIndex        =   12
         Top             =   240
         Width           =   4995
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2000
         Left            =   9000
         Picture         =   "FrmLivRelProdutos.frx":0EDE
         Stretch         =   -1  'True
         Top             =   500
         Width           =   2000
      End
   End
End
Attribute VB_Name = "FrmLivRelProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    TxtDatMin = MDataPri(TblWorkEmp("Data"))
    TxtDatMax = MDataUlt(TblWorkEmp("Data"))
    '*********************************************************************************************************************************
    CarregaEmpresa
    '*********************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.Selected(A) = True
        End If
    Next A
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA VARCHAR2(2),"
    SQL = SQL + " PERIODO VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresa.List(A), 2)) + ","
        SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivProdutosRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivProdutosRel" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + " EMPRESA  VARCHAR2(2)," + Chr(13)
    SQL = SQL + " PRODUTO  VARCHAR2(7)," + Chr(13)
    SQL = SQL + " TP       VARCHAR2(1)," + Chr(13)
    SQL = SQL + " CFOP     VARCHAR2(4)," + Chr(13)
    SQL = SQL + " CST      VARCHAR2(3)," + Chr(13)
    SQL = SQL + " ALIQUOTA NUMBER (10,3)," + Chr(13)
    SQL = SQL + " REDUCAO  NUMBER (10,4))" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indice ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivProdutosRel_0 ON " + "T" + UsuarioCodigo + "_LivProdutosRel (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivProdutosRel_1 ON " + "T" + UsuarioCodigo + "_LivProdutosRel (Produto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivProdutosRel_2 ON " + "T" + UsuarioCodigo + "_LivProdutosRel (Tp) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivProdutosRel_3 ON " + "T" + UsuarioCodigo + "_LivProdutosRel (Cfop) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivProdutosRel_4 ON " + "T" + UsuarioCodigo + "_LivProdutosRel (Cst) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivProdutosRel_5 ON " + "T" + UsuarioCodigo + "_LivProdutosRel (Aliquota) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivProdutosRel_6 ON " + "T" + UsuarioCodigo + "_LivProdutosRel (Reducao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkOpcao(0).Value = 1 Then
        '************************************************************************************************************************
        Me.Caption = "Analisando Entradas (GEMS) ...": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivProdutosRel" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " 'G'," + Chr(13)
        SQL = SQL + " I.Cfop," + Chr(13)
        SQL = SQL + " I.Cst," + Chr(13)
        SQL = SQL + " I.Icms As Aliquota," + Chr(13)
        SQL = SQL + " I.Reducao" + Chr(13)
        SQL = SQL + " FROM EstGems G,EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   G.TipoGems = '1'" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " 'G'," + Chr(13)
        SQL = SQL + " I.Cfop," + Chr(13)
        SQL = SQL + " I.Cst," + Chr(13)
        SQL = SQL + " I.Icms," + Chr(13)
        SQL = SQL + " I.Reducao" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If ChkOpcao(1).Value = 1 Then
        '************************************************************************************************************************
        Me.Caption = "Analisando Saídas (VENDAPEDIDO) ...": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivProdutosRel" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " 'P'," + Chr(13)
        SQL = SQL + " I.Cfop," + Chr(13)
        SQL = SQL + " I.Cst," + Chr(13)
        SQL = SQL + " I.Icms As Aliquota," + Chr(13)
        SQL = SQL + " I.Reducao" + Chr(13)
        SQL = SQL + " FROM VendaPedido P,VendaPedidoItem I" + Chr(13)
        SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   P.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   P.EntSai = 'S'" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " 'P'," + Chr(13)
        SQL = SQL + " I.Cfop," + Chr(13)
        SQL = SQL + " I.Cst," + Chr(13)
        SQL = SQL + " I.Icms," + Chr(13)
        SQL = SQL + " I.Reducao" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If ChkOpcao(2).Value = 1 Then
        '************************************************************************************************************************
        Me.Caption = "Analisando Pdv (VENDAECF) ...": DoEvents
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivProdutosRel" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " 'E'," + Chr(13)
        SQL = SQL + " I.Cfop," + Chr(13)
        SQL = SQL + " I.Cst," + Chr(13)
        SQL = SQL + " I.Aliquota," + Chr(13)
        SQL = SQL + " 0 AS Reducao" + Chr(13)
        SQL = SQL + " FROM VendaEcf V,VendaEcfCupomItem I" + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " 'E'," + Chr(13)
        SQL = SQL + " I.Cfop," + Chr(13)
        SQL = SQL + " I.Cst," + Chr(13)
        SQL = SQL + " I.Aliquota"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + "LivRelProdutos" + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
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
