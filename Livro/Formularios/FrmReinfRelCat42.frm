VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmReinfRelCat42 
   Caption         =   "Relatório da Cat 42 SP"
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
   Icon            =   "FrmReinfRelCat42.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6405
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11500
      Begin VB.OptionButton OptEntSai 
         Caption         =   "Saídas"
         Height          =   315
         Index           =   1
         Left            =   6150
         TabIndex        =   2
         Top             =   1110
         Width           =   2085
      End
      Begin VB.OptionButton OptEntSai 
         Caption         =   "Entradas"
         Height          =   315
         Index           =   0
         Left            =   4170
         TabIndex        =   1
         Top             =   1110
         Value           =   -1  'True
         Width           =   1635
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   1000
         Left            =   6060
         Picture         =   "FrmReinfRelCat42.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5000
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   1000
         Left            =   390
         Picture         =   "FrmReinfRelCat42.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   5000
         Width           =   5000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5460
         Top             =   5880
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
         Height          =   525
         Left            =   3360
         TabIndex        =   3
         Top             =   2250
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   926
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
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   870
            MaxLength       =   10
            TabIndex        =   5
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2790
            MaxLength       =   10
            TabIndex        =   7
            Top             =   150
            Width           =   1400
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "Período :"
            Height          =   210
            Left            =   120
            TabIndex        =   4
            Top             =   180
            Width           =   630
         End
         Begin VB.Label LblData_A 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2490
            TabIndex        =   6
            Top             =   180
            Width           =   120
         End
      End
   End
End
Attribute VB_Name = "FrmReinfRelCat42"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    TxtDataMin = MDataPri(TblWorkEmp("Data"))
    TxtDataMax = TblWorkEmp("Data")
    '****************************************************************************************************************************
    TxtDataMin.SetFocus
    '****************************************************************************************************************************
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    TxtDataMin.BackColor = &H80000005
    If Len(TxtDataMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
    End If
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    TxtDataMax.BackColor = &H80000005
    If Len(TxtDataMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Periodo       VARCHAR2(50) " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,Periodo)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("PERIODO:" + TxtDataMin + " A " + TxtDataMax)
    SQL = SQL + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    
    
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_Cat42Tmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_Cat42Tmp AS" + Chr(13)
    SQL = SQL + " SELECT 'G' AS Tipo,G.Registro,G.Data,G.Documento,G.DocumentoSerie,G.DocumentoEmitente AS Participante,F.Nome,F.CnpjCpf,I.Produto" + Chr(13)
    SQL = SQL + " FROM   EstGems G,EstGemsItem I,CadFornecedor F" + Chr(13)
    SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDataMin, MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND    NVL(I.ValorIcmsSt,0)> 0" + Chr(13)
    SQL = SQL + " AND    G.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT 'P' AS Tipo,V.Registro,V.DataPedido AS Data,V.Nota AS Documento,V.Serie AS Serie,V.Destinatario AS Participante,D.Nome,D.CnpjCpf,I.Produto" + Chr(13)
    SQL = SQL + " FROM   VendaPedido V,VendaPedidoItem I,CadDestinatario D" + Chr(13)
    SQL = SQL + " WHERE  V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND    V.Destinatario = D.Codigo" + Chr(13)
    SQL = SQL + " AND    V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    V.DataPedido " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    NVL(I.ValorIcmsSt,0) + NVL(I.ValorIcms_St,0) > 0" + Chr(13)
    SQL = SQL + " AND    SUBSTR(I.Cfop,2,3)= '411'" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT 'X' AS Tipo,G.Registro,G.Data,G.Documento,G.DocumentoSerie,G.DocumentoEmitente AS Participante,F.Nome,F.CnpjCpf,I.Produto" + Chr(13)
    SQL = SQL + " FROM   EstGems G,EstGemsItem I,CadFornecedor F" + Chr(13)
    SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDataMin, MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND    NVL(I.ValorIcmsSt,0)> 0" + Chr(13)
    SQL = SQL + " AND    G.ChaveNfe IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cat42TmpPar ON " + "T" + UsuarioCodigo + "_Cat42Tmp(Participante)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cat42TmpReg ON " + "T" + UsuarioCodigo + "_Cat42Tmp(Registro)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cat42TmpPrd ON " + "T" + UsuarioCodigo + "_Cat42Tmp(Produto)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cat42TmpTip ON " + "T" + UsuarioCodigo + "_Cat42Tmp(Tipo)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cat42TmpPar ON " + "T" + UsuarioCodigo + "_Cat42Tmp(Participante)COMPUTE STATISTICS NOLOGGING"
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivReinfRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If OptEntSai(0).Value = True Then
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivReinfRel" + Chr(13)
        SQL = SQL + " ("
        SQL = SQL + " Registro       VARCHAR2(16) ," + Chr(13)
        SQL = SQL + " ChaveNfe       VARCHAR2(44) ," + Chr(13)
        SQL = SQL + " Data           Date         ," + Chr(13)
        SQL = SQL + " Sequencia      NUMBER(10)   ," + Chr(13)
        SQL = SQL + " Indicador      VARCHAR2(1)  ," + Chr(13)
        SQL = SQL + " Produto        VARCHAR2(15) ," + Chr(13)
        SQL = SQL + " Cfop           VARCHAR2(4)  ," + Chr(13)
        SQL = SQL + " Quantidade     NUMBER(12,3) ," + Chr(13)
        SQL = SQL + " Aliquota       NUMBER(10,3) ," + Chr(13)
        SQL = SQL + " Icms           NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Confronto      NUMBER(10)   ," + Chr(13)
        SQL = SQL + " Enquadramento  VARCHAR2(10)  " + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivReinfRel" + Chr(13)
        SQL = SQL + "  SELECT" + Chr(13)
        SQL = SQL + "        G.Registro," + Chr(13)
        SQL = SQL + "        G.ChaveNfe," + Chr(13)
        SQL = SQL + "        G.Data," + Chr(13)
        SQL = SQL + "        RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto) AS Sequencia," + Chr(13)
        SQL = SQL + "        '0' AS Indicador," + Chr(13)
        SQL = SQL + "        P.Referencia AS Produto," + Chr(13)
        SQL = SQL + "        I.Cfop," + Chr(13)
        SQL = SQL + "        I.Quantidade*I.Embalagem AS Quantidade," + Chr(13)
        SQL = SQL + "        I.Icms AS Aliquota," + Chr(13)
        SQL = SQL + "        I.ValorIcmsSt AS Icms," + Chr(13)
        SQL = SQL + "        0 AS Confronto," + Chr(13)
        SQL = SQL + "        '' AS Enquadramento" + Chr(13)
        SQL = SQL + "  FROM EstGems G," + Chr(13)
        SQL = SQL + "       EstGemsItem I," + Chr(13)
        SQL = SQL + "       CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "  AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "  AND(G.Registro,I.Produto) IN (SELECT Registro,Produto" + Chr(13)
        SQL = SQL + "                                FROM T001_Cat42Tmp" + Chr(13)
        SQL = SQL + "                                WHERE Tipo = 'G'" + Chr(13)
        SQL = SQL + "                               )" + Chr(13)
        SQL = SQL + "  AND   G.ChaveNfe IS NOT NULL" + Chr(13)
        SQL = SQL + "  ORDER BY G.Data," + Chr(13)
        SQL = SQL + "           G.ChaveNfe," + Chr(13)
        SQL = SQL + "          RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptEntSai(1).Value = True Then
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivReinfRel" + Chr(13)
        SQL = SQL + " ("
        SQL = SQL + " Registro       VARCHAR2(8)  ," + Chr(13)
        SQL = SQL + " ChaveNfe       VARCHAR2(44) ," + Chr(13)
        SQL = SQL + " Data           Date         ," + Chr(13)
        SQL = SQL + " Sequencia      NUMBER(10)   ," + Chr(13)
        SQL = SQL + " Indicador      VARCHAR2(1)  ," + Chr(13)
        SQL = SQL + " Produto        VARCHAR2(15) ," + Chr(13)
        SQL = SQL + " Cfop           VARCHAR2(4)  ," + Chr(13)
        SQL = SQL + " Quantidade     NUMBER(12,3) ," + Chr(13)
        SQL = SQL + " Aliquota       NUMBER(10,3) ," + Chr(13)
        SQL = SQL + " Icms           NUMBER(16,4) ," + Chr(13)
        SQL = SQL + " Confronto      NUMBER(10)   ," + Chr(13)
        SQL = SQL + " Enquadramento  VARCHAR2(10)  " + Chr(13)
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivReinfRel" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + "        V.Registro," + Chr(13)
        SQL = SQL + "        V.ChaveNfe," + Chr(13)
        SQL = SQL + "        V.DataPedido AS Data," + Chr(13)
        SQL = SQL + "        RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto) AS Sequencia," + Chr(13)
        SQL = SQL + "        '1' AS Indicador," + Chr(13)
        SQL = SQL + "        P.Referencia AS Produto," + Chr(13)
        SQL = SQL + "        I.Cfop," + Chr(13)
        SQL = SQL + "        I.Quantidade," + Chr(13)
        SQL = SQL + "        I.Icms AS Aliquota," + Chr(13)
        SQL = SQL + "        NVL(I.ValorIcmsSt,0) + NVL(I.ValorIcms_St,0) AS Icms," + Chr(13)
        SQL = SQL + "        I.ValorIcms AS Confronto," + Chr(13)
        SQL = SQL + "        '1' AS Enquadramento" + Chr(13)
        SQL = SQL + "  FROM VendaPedido V," + Chr(13)
        SQL = SQL + "       VendaPedidoItem I," + Chr(13)
        SQL = SQL + "       CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "  AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "  AND(V.Registro,I.Produto) IN (SELECT Registro,Produto" + Chr(13)
        SQL = SQL + "                                FROM T001_Cat42Tmp" + Chr(13)
        SQL = SQL + "                                WHERE Tipo = 'P'" + Chr(13)
        SQL = SQL + "                               )" + Chr(13)
        SQL = SQL + "  AND   V.ChaveNfe IS NOT NULL" + Chr(13)
        SQL = SQL + "  ORDER BY V.DataPedido," + Chr(13)
        SQL = SQL + "           V.ChaveNfe," + Chr(13)
        SQL = SQL + "          RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " ALTER TABLE  T" + UsuarioCodigo + "_LivReinfRel ADD (Empresa VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE T" + UsuarioCodigo + "_LivReinfRel SET Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    If OptEntSai(0).Value = True Then
       Rpt = "LivReInfCat42Ent.rpt"
    Else
       Rpt = "LivReInfCat42Sai.rpt"
    End If
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Titulo
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivReInfCat42Ent.Rpt") Then Sql_LivReInfEnt
    If UCase(Rpt) = UCase("LivReInfCat42Sai.Rpt") Then Sql_LivReInfSai
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Sql_LivReInfEnt()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivReinfRel.ChaveNfe," + Chr(13)
    SQL = SQL + "     LivReinfRel.Data," + Chr(13)
    SQL = SQL + "     LivReinfRel.Sequencia," + Chr(13)
    SQL = SQL + "     LivReinfRel.Indicador," + Chr(13)
    SQL = SQL + "     LivReinfRel.Produto," + Chr(13)
    SQL = SQL + "     LivReinfRel.Cfop," + Chr(13)
    SQL = SQL + "     LivReinfRel.Quantidade," + Chr(13)
    SQL = SQL + "     LivReinfRel.Aliquota," + Chr(13)
    SQL = SQL + "     LivReinfRel.Icms," + Chr(13)
    SQL = SQL + "     LivReinfRel.ConfRONTo," + Chr(13)
    SQL = SQL + "     LivReinfRel.Empresa," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     CadProduto.Nome," + Chr(13)
    SQL = SQL + "     EstGems.Registro," + Chr(13)
    SQL = SQL + "     EstGems.Documento," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEspecie," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivReinfRel LivReinfRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".EstGems EstGems," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor" + Chr(13)
    SQL = SQL + " WHERE LivReinfRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivReinfRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivReinfRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivReinfRel.Produto = CadProduto.Referencia" + Chr(13)
    SQL = SQL + " AND   LivReinfRel.Registro = EstGems.Registro" + Chr(13)
    SQL = SQL + " AND   EstGems.DocumentoEmitente = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivReinfRel.Data ASC," + Chr(13)
    SQL = SQL + "     LivReinfRel.ChaveNfe ASC," + Chr(13)
    SQL = SQL + "     LivReinfRel.Sequencia ASC" + Chr(13)
End Sub
Private Sub Sql_LivReInfSai()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivReinfRel.Registro," + Chr(13)
    SQL = SQL + "     LivReinfRel.ChaveNfe," + Chr(13)
    SQL = SQL + "     LivReinfRel.Data," + Chr(13)
    SQL = SQL + "     LivReinfRel.Sequencia," + Chr(13)
    SQL = SQL + "     LivReinfRel.Indicador," + Chr(13)
    SQL = SQL + "     LivReinfRel.Produto," + Chr(13)
    SQL = SQL + "     LivReinfRel.Cfop," + Chr(13)
    SQL = SQL + "     LivReinfRel.Quantidade," + Chr(13)
    SQL = SQL + "     LivReinfRel.Aliquota," + Chr(13)
    SQL = SQL + "     LivReinfRel.Icms," + Chr(13)
    SQL = SQL + "     LivReinfRel.ConfRONTo," + Chr(13)
    SQL = SQL + "     LivReinfRel.Empresa," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     CadProduto.Nome," + Chr(13)
    SQL = SQL + "     VendaPedido.Destinatario," + Chr(13)
    SQL = SQL + "     VendaPedido.Nota," + Chr(13)
    SQL = SQL + "     VendaPedido.Serie," + Chr(13)
    SQL = SQL + "     CADDESTINATARIO.NomeFat," + Chr(13)
    SQL = SQL + "     CADDESTINATARIO.CnpjCpf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivReinfRel LivReinfRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".VendaPedido VendaPedido," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CADDESTINATARIO CADDESTINATARIO" + Chr(13)
    SQL = SQL + " WHERE LivReinfRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivReinfRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivReinfRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivReinfRel.Produto = CadProduto.Referencia" + Chr(13)
    SQL = SQL + " AND   LivReinfRel.Registro = VendaPedido.Registro" + Chr(13)
    SQL = SQL + " AND   VendaPedido.Destinatario = CADDESTINATARIO.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivReinfRel.Data ASC," + Chr(13)
    SQL = SQL + "     LivReinfRel.ChaveNfe ASC," + Chr(13)
    SQL = SQL + "     LivReinfRel.Sequencia ASC" + Chr(13)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


