VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivCat42 
   Caption         =   " CAT 42, de 21-05-2018 "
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
   Icon            =   "FrmLivCat42.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      Begin VB.OptionButton OptRemessa 
         Caption         =   "02-Substituição"
         ForeColor       =   &H00C000C0&
         Height          =   285
         Index           =   2
         Left            =   6480
         TabIndex        =   12
         Top             =   1680
         Width           =   1485
      End
      Begin VB.OptionButton OptRemessa 
         Caption         =   "01-Intimação"
         ForeColor       =   &H00C000C0&
         Height          =   285
         Index           =   1
         Left            =   4980
         TabIndex        =   11
         Top             =   1650
         Width           =   1215
      End
      Begin VB.OptionButton OptRemessa 
         Caption         =   "00-Regular"
         ForeColor       =   &H00C000C0&
         Height          =   285
         Index           =   0
         Left            =   3480
         TabIndex        =   10
         Top             =   1650
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   315
         Left            =   495
         Top             =   4200
         Visible         =   0   'False
         Width           =   10500
         _ExtentX        =   18521
         _ExtentY        =   556
         ForeColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   192
         Picture         =   "FrmLivCat42.frx":08CA
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin VB.TextBox TxtCaminho 
         Height          =   315
         Left            =   2800
         TabIndex        =   4
         Top             =   3500
         Width           =   6630
      End
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   10290
         TabIndex        =   5
         Top             =   3500
         Width           =   385
      End
      Begin Threed.SSCommand CmdCancel 
         Height          =   900
         Left            =   7500
         TabIndex        =   8
         ToolTipText     =   "Sair"
         Top             =   5200
         Width           =   3300
         _Version        =   65536
         _ExtentX        =   5821
         _ExtentY        =   1587
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivCat42.frx":08E6
      End
      Begin Threed.SSCommand CmdOk 
         Height          =   900
         Left            =   4000
         TabIndex        =   7
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5200
         Width           =   3300
         _Version        =   65536
         _ExtentX        =   5821
         _ExtentY        =   1587
         _StockProps     =   78
         Caption         =   "&Gerar"
         Outline         =   0   'False
         Picture         =   "FrmLivCat42.frx":0C00
      End
      Begin Threed.SSCommand CmdRel 
         Height          =   900
         Left            =   500
         TabIndex        =   6
         ToolTipText     =   "Relatório Demonstrativo"
         Top             =   5200
         Width           =   3300
         _Version        =   65536
         _ExtentX        =   5821
         _ExtentY        =   1587
         _StockProps     =   78
         Caption         =   "&Demonstrativo"
         Outline         =   0   'False
         Picture         =   "FrmLivCat42.frx":0F1A
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   11010
         Top             =   6000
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
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   315
         Left            =   495
         TabIndex        =   9
         Top             =   4500
         Visible         =   0   'False
         Width           =   10500
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   1575
         Left            =   800
         Picture         =   "FrmLivCat42.frx":1234
         Stretch         =   -1  'True
         Top             =   300
         Width           =   1635
      End
      Begin VB.Label LblMens 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "GERANDO : F:\INTEGRADO\"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4185
         TabIndex        =   2
         Top             =   2430
         Width           =   2655
      End
      Begin VB.Label LblCaminho 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   500
         TabIndex        =   3
         Top             =   3500
         Width           =   1545
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Ressarcimento de Substituição Tributária do ICMS - Situação Atual"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   1095
         Left            =   2700
         TabIndex        =   1
         Top             =   600
         Width           =   6000
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1575
         Left            =   9000
         Picture         =   "FrmLivCat42.frx":29BF
         Stretch         =   -1  'True
         Top             =   300
         Width           =   1635
      End
   End
End
Attribute VB_Name = "FrmLivCat42"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Arq As String
Dim ArqMes As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    If Not (ArquivExiste(CaminhoRelatorio + "Cat42." + LCase("Txt"))) Then
       CmdBusCam_Click
       Exit Sub
    End If
    '****************************************************************************************************************************
    LocalTxt
    '****************************************************************************************************************************
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtCaminho
    FrmCaminho.Show
End Sub
Private Sub TxtCaminho_Change()
    If Trim(TxtCaminho) <> "" Then
        Close #1
        Open CaminhoRelatorio + "Cat42." + LCase("Txt") For Output As #1
        Print #1, TxtCaminho
        Close #1
        LocalTxt
    End If
End Sub
Private Sub TxtCaminho_GotFocus()
    TxtCaminho = UCase(TxtCaminho)
    TxtCaminho.SelStart = 0
    TxtCaminho.SelLength = Len(TxtCaminho)
    TxtCaminho.BackColor = &H80000016
End Sub
Private Sub TxtCaminho_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCaminho_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaminho_LostFocus()
    TxtCaminho.BackColor = &H80000005
    Open CaminhoRelatorio + "Cat42." + LCase("Txt") For Output As #1
    Print #1, TxtCaminho
    Close #1
    LocalTxt
End Sub
Private Sub LocalTxt()
    '****************************************************************************************************************************
    LblMens = ""
    '****************************************************************************************************************************
    On Error GoTo 1000
    '****************************************************************************************************************************
    Open CaminhoRelatorio + "Cat42." + LCase("Txt") For Input As #1
    Line Input #1, WW
    TxtCaminho = WW
    LblMens = "GERANDO : " + TxtCaminho + "Cat42_" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYYYY") + "." + LCase("Txt")
    Close #1
    '****************************************************************************************************************************
1000
    Close #1
End Sub
Private Sub CmdRel_Click()
    '****************************************************************************************************************************
    Dim Numeral                                                                As Integer
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblNavegacao.Visible = True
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
    SQL = SQL + " AND    G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND    NVL(I.ValorIcmsSt,0)> 0" + Chr(13)
    SQL = SQL + " AND    G.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT 'P' AS Tipo,V.Registro,V.DataPedido AS Data,V.Nota AS Documento,V.Serie AS Serie,V.Destinatario AS Participante,D.Nome,D.CnpjCpf,I.Produto" + Chr(13)
    SQL = SQL + " FROM   VendaPedido V,VendaPedidoItem I,CadDestinatario D" + Chr(13)
    SQL = SQL + " WHERE  V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND    V.Destinatario = D.Codigo" + Chr(13)
    SQL = SQL + " AND    V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND    NVL(I.ValorIcmsSt,0) + NVL(I.ValorIcms_St,0) > 0" + Chr(13)
    SQL = SQL + " AND    SUBSTR(I.Cfop,2,3)= '411'" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT 'X' AS Tipo,G.Registro,G.Data,G.Documento,G.DocumentoSerie,G.DocumentoEmitente AS Participante,F.Nome,F.CnpjCpf,I.Produto" + Chr(13)
    SQL = SQL + " FROM   EstGems G,EstGemsItem I,CadFornecedor F" + Chr(13)
    SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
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
          
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_AliquotaInternaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_AliquotaInternaTmp AS" + Chr(13)
    SQL = SQL + " SELECT P.Codigo," + Chr(13)
    SQL = SQL + "  P.Nome," + Chr(13)
    SQL = SQL + "  Al.Aliquota," + Chr(13)
    SQL = SQL + "  Al.Reducao," + Chr(13)
    SQL = SQL + "  ROUND(Al.Aliquota * (1 - Al.Reducao / 100) ,2) AS AliquotaInterna" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".Produtos P " + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Produtos_Impostos Pi" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Figura_Fiscal_Grade Ffg" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Grade_Tributaria GT" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Pessoas Pe" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Aliquota Al" + Chr(13)
    SQL = SQL + "  WHERE      P.Codigo = Pi.Codigo" + Chr(13)
    SQL = SQL + "  AND        P.InAtivo = 'N'" + Chr(13)
    SQL = SQL + "  AND        Pi.Loja IN  (SELECT V.Codigo" + Chr(13)
    SQL = SQL + "                          FROM " + CaminhoSistemaTerceiros + ".Vi_Loja V," + Chr(13)
    SQL = SQL + "                          VinculoEmpresa L" + Chr(13)
    SQL = SQL + "                          WHERE V.NumeroLoja = TO_NUMBER(L.Empresa) " + Chr(13)
    SQL = SQL + "                          AND   L.Codigo  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                          ) " + Chr(13)
    SQL = SQL + "  AND        Ffg.ChaveFigura = Pi.FiguraFiscal" + Chr(13)
    SQL = SQL + "  AND        GT.Chave = Ffg.Grade" + Chr(13)
    SQL = SQL + "  AND        GT.Tipo = 'S'" + Chr(13)
    SQL = SQL + "  AND        Pe.Codigo = Pi.Loja" + Chr(13)
    SQL = SQL + "  AND        Pe.Loja = 'S'" + Chr(13)
    SQL = SQL + "  AND        Pe.TipoGrade = GT.TipoGrade" + Chr(13)
    SQL = SQL + "  AND        Pe.Estado = GT.Uf_Origem" + Chr(13)
    SQL = SQL + "  AND        Pe.Estado = GT.Uf_Destino" + Chr(13)
    SQL = SQL + "  AND        Al.Codigo = GT.Aliquota" + Chr(13)
    SQL = SQL + "  AND        Pi.Icms = 'F'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    
    
    
    
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_AliquotaInternaTmp ON " + "T" + UsuarioCodigo + "_AliquotaInternaTmp (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Cat42Rel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Cat42Rel AS" + Chr(13)
    SQL = SQL + " SELECT DISTINCT *" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "(" + Chr(13)
    SQL = SQL + "      SELECT SUBSTR(T.Registro,1,2) AS Empresa," + Chr(13)
    SQL = SQL + "             P.Codigo AS Codigo," + Chr(13)
    SQL = SQL + "             T.Tipo," + Chr(13)
    SQL = SQL + "             T.Registro," + Chr(13)
    SQL = SQL + "             T.Data," + Chr(13)
    SQL = SQL + "             T.Documento," + Chr(13)
    SQL = SQL + "             T.DocumentoSerie," + Chr(13)
    SQL = SQL + "             T.Participante," + Chr(13)
    SQL = SQL + "             T.Nome AS ParticipanteNome," + Chr(13)
    SQL = SQL + "             T.CnpjCpf AS ParticipanteCnpjCpf," + Chr(13)
    SQL = SQL + "             T.Produto AS CodigoProduto," + Chr(13)
    SQL = SQL + "             P.Referencia AS Produto," + Chr(13)
    SQL = SQL + "             P.NomeComplementar AS Nome," + Chr(13)
    SQL = SQL + "             P.Unidade," + Chr(13)
    SQL = SQL + "             DECODE(P.Ean,'0000000000000',P.Ean13,Ean) AS Ean," + Chr(13)
    SQL = SQL + "             P.Dip AS Ncm," + Chr(13)
    SQL = SQL + "             A.AliquotaInterna AS AliqInternaIcms," + Chr(13)
    SQL = SQL + "             P.Cest" + Chr(13)
    SQL = SQL + "      FROM CadProduto P," + Chr(13)
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_Cat42Tmp T," + Chr(13)
    SQL = SQL + "           " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqIcms" + Link + " V," + Chr(13)
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_AliquotaInternaTmp A" + Chr(13)
    SQL = SQL + "      WHERE P.Codigo = T.Produto" + Chr(13)
    SQL = SQL + "      AND   TO_NUMBER(P.Referencia) = V.Produto" + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + "      AND   TO_NUMBER(P.Referencia) = A.Codigo (+)" + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
       SQL = SQL + "      AND   TO_NUMBER(P.Referencia) = A.Codigo" + Chr(13)
    End If
    SQL = SQL + ") A" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Cat42Rel ADD (Qt_Prod_St_Comp  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Cat42Rel ADD (Vr_Icms_St_Comp  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Cat42Rel ADD (Vr_Fem_St_Comp  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Cat42Rel ADD (Qt_Prod_St_Rest NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Cat42Rel ADD (Vr_Icms_St_Rest  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Cat42Rel ADD (Vr_Fem_St_Rest  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Cat42ResTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Cat42ResTmp AS" + Chr(13)
    SQL = SQL + "        SELECT" + Chr(13)
    SQL = SQL + "             'G' AS Tipo," + Chr(13)
    SQL = SQL + "              G.Registro," + Chr(13)
    SQL = SQL + "              I.Produto," + Chr(13)
    SQL = SQL + "              0 AS Qt_Prod_St_Comp," + Chr(13)
    SQL = SQL + "              0 AS Vr_Icms_St_Comp," + Chr(13)
    SQL = SQL + "              0 AS Vr_Fem_St_Comp," + Chr(13)
    SQL = SQL + "              I.Quantidade*I.Embalagem AS Qt_Prod_St_Rest," + Chr(13)
    SQL = SQL + "              I.ValorIcmsSt AS Vr_Icms_St_Rest," + Chr(13)
    SQL = SQL + "              I.FecpSt AS Vr_Fem_St_Rest" + Chr(13)
    SQL = SQL + "        FROM EstGems G," + Chr(13)
    SQL = SQL + "             EstGemsItem I," + Chr(13)
    SQL = SQL + "             CadProduto P" + Chr(13)
    SQL = SQL + "        WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + "        AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "        AND (G.Registro,I.Produto) IN (SELECT Registro,Produto" + Chr(13)
    SQL = SQL + "                                       FROM " + "T" + UsuarioCodigo + "_Cat42Tmp" + Chr(13)
    SQL = SQL + "                                       WHERE Tipo = 'G'" + Chr(13)
    SQL = SQL + "                                      )" + Chr(13)
    SQL = SQL + "        AND   G.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + "        UNION" + Chr(13)
    SQL = SQL + "        SELECT" + Chr(13)
    SQL = SQL + "             'P' AS Tipo," + Chr(13)
    SQL = SQL + "              V.Registro," + Chr(13)
    SQL = SQL + "              I.Produto," + Chr(13)
    SQL = SQL + "              I.Quantidade AS Qt_Prod_St_Comp," + Chr(13)
    SQL = SQL + "              NVL(I.ValorIcmsSt,0) + NVL(I.ValorIcms_St,0) AS Vr_Icms_St_Comp," + Chr(13)
    SQL = SQL + "              0 AS Vr_Fem_St_Comp," + Chr(13)
    SQL = SQL + "              0 AS Qt_Prod_St_Rest," + Chr(13)
    SQL = SQL + "              0 AS Vr_Icms_St_Rest," + Chr(13)
    SQL = SQL + "              0 AS Vr_Fem_St_Rest" + Chr(13)
    SQL = SQL + "        FROM VendaPedido V," + Chr(13)
    SQL = SQL + "             VendaPedidoItem I," + Chr(13)
    SQL = SQL + "             CadProduto P" + Chr(13)
    SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "        AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "        AND(V.Registro,I.Produto) IN (SELECT Registro,Produto" + Chr(13)
    SQL = SQL + "                                      FROM " + "T" + UsuarioCodigo + "_Cat42Tmp" + Chr(13)
    SQL = SQL + "                                      WHERE Tipo = 'P'" + Chr(13)
    SQL = SQL + "                                     ) " + Chr(13)
    SQL = SQL + "        AND   V.ChaveNfe IS NOT NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cat42ResTmpReg ON " + "T" + UsuarioCodigo + "_Cat42ResTmp(Registro)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cat42ResTmpPrd ON " + "T" + UsuarioCodigo + "_Cat42ResTmp(Produto)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cat42ResTmpTip ON " + "T" + UsuarioCodigo + "_Cat42ResTmp(Tipo)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_Cat42Rel A SET" + Chr(13)
        SQL = SQL + "(" + Chr(13)
        SQL = SQL + "   A.Qt_Prod_St_Comp," + Chr(13)
        SQL = SQL + "   A.Vr_Icms_St_Comp," + Chr(13)
        SQL = SQL + "   A.Vr_Fem_St_Comp," + Chr(13)
        SQL = SQL + "   A.Qt_Prod_St_REst," + Chr(13)
        SQL = SQL + "   A.Vr_Icms_St_REst," + Chr(13)
        SQL = SQL + "   A.Vr_Fem_St_REst" + Chr(13)
        SQL = SQL + " )=(SELECT" + Chr(13)
        SQL = SQL + "              SUM(B.Qt_Prod_St_Comp)," + Chr(13)
        SQL = SQL + "              SUM(B.Vr_Icms_St_Comp)," + Chr(13)
        SQL = SQL + "              SUM(B.Vr_Fem_St_Comp)," + Chr(13)
        SQL = SQL + "              SUM(B.Qt_Prod_St_REst)," + Chr(13)
        SQL = SQL + "              SUM(B.Vr_Icms_St_REst)," + Chr(13)
        SQL = SQL + "              SUM(B.Vr_Fem_St_REst)" + Chr(13)
        SQL = SQL + "       FROM   " + "T" + UsuarioCodigo + "_Cat42ResTmp B" + Chr(13)
        SQL = SQL + "       WHERE  A.Tipo=B.Tipo" + Chr(13)
        SQL = SQL + "       AND    A.Registro=B.Registro" + Chr(13)
        SQL = SQL + "       AND    A.CodigoProduto=B.Produto" + Chr(13)
        SQL = SQL + "    )" + Chr(13)
        SQL = SQL + " WHERE  EXISTS(SELECT 1 FROM   " + "T" + UsuarioCodigo + "_Cat42ResTmp B" + Chr(13)
        SQL = SQL + "               WHERE  A.Tipo=B.Tipo" + Chr(13)
        SQL = SQL + "               AND    A.Registro=B.Registro" + Chr(13)
        SQL = SQL + "               AND    A.CodigoProduto=B.Produto" + Chr(13)
        SQL = SQL + "             )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Tipo," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " SUM(Qt_Prod_St_Comp) AS Qt_Prod_St_Comp," + Chr(13)
        SQL = SQL + " SUM(Vr_Icms_St_Comp) AS Vr_Icms_St_Comp," + Chr(13)
        SQL = SQL + " SUM(Vr_Fem_St_Comp) AS Vr_Fem_St_Comp," + Chr(13)
        SQL = SQL + " SUM(Qt_Prod_St_REst) AS Qt_Prod_St_REst," + Chr(13)
        SQL = SQL + " SUM(Vr_Icms_St_REst) AS Vr_Icms_St_REst," + Chr(13)
        SQL = SQL + " SUM(Vr_Fem_St_REst) AS Vr_Fem_St_REst" + Chr(13)
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_Cat42ResTmp" + Chr(13)
        SQL = SQL + " GROUP BY Registro," + Chr(13)
        SQL = SQL + "          Tipo," + Chr(13)
        SQL = SQL + "          Produto" + Chr(13)
        '****************************************************************************************************************************
        Set TblConsExist = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If Not (TblConsExist.EOF) Then
            TblConsExist.MoveFirst
            While Not (TblConsExist.EOF)
                '*************************************************************************************************************
                SQL = " UPDATE " + "T" + UsuarioCodigo + "_Cat42ResTmp SET" + Chr(13)
                SQL = SQL + " Qt_Prod_St_Comp = " + MSqlNum(TblConsExist("Qt_Prod_St_Comp")) + "," + Chr(13)
                SQL = SQL + " Vr_Icms_St_Comp = " + MSqlNum(TblConsExist("Vr_Icms_St_Comp")) + "," + Chr(13)
                SQL = SQL + " Vr_Fem_St_Comp = " + MSqlNum(TblConsExist("Vr_Fem_St_Comp")) + "," + Chr(13)
                SQL = SQL + " Qt_Prod_St_REst = " + MSqlNum(TblConsExist("Qt_Prod_St_REst")) + "," + Chr(13)
                SQL = SQL + " Vr_Icms_St_REst = " + MSqlNum(TblConsExist("Vr_Icms_St_REst")) + "," + Chr(13)
                SQL = SQL + " Vr_Fem_St_REst = " + MSqlNum(TblConsExist("Vr_Fem_St_REst")) + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsExist("Registro"))
                SQL = SQL + " AND   Tipo = " + MSqlStr(TblConsExist("Tipo"))
                SQL = SQL + " AND   Produto = " + MSqlStr(TblConsExist("Produto"))
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                TblConsExist.MoveNext
                '*************************************************************************************************************
            Wend
        End If
        '****************************************************************************************************************************
        Set TblConsExist = Nothing
        '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
   'SQL = " UPDATE  " + "T" + UsuarioCodigo + "_Cat42Rel SET" + Chr(13)
   'SQL = SQL + " Vr_Fem_St_REst = NVL(Vr_Fem_St_REst,0)"
   'AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblNavegacao.Caption = "": DoEvents
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    LblNavegacao.Visible = False
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "Cat42.rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    Imprimir.WindowTitle = "Relatório da Cat42"
    '****************************************************************************************************************************
    Sql_Cat42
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
Private Sub Sql_Cat42()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "         Cat42Rel.Empresa," + Chr(13)
    SQL = SQL + "         Cat42Rel.Tipo," + Chr(13)
    SQL = SQL + "         Cat42Rel.Registro," + Chr(13)
    SQL = SQL + "         Cat42Rel.Data," + Chr(13)
    SQL = SQL + "         Cat42Rel.Documento," + Chr(13)
    SQL = SQL + "         Cat42Rel.DocumentoSerie," + Chr(13)
    SQL = SQL + "         Cat42Rel.Participante," + Chr(13)
    SQL = SQL + "         Cat42Rel.ParticipanteNome," + Chr(13)
    SQL = SQL + "         Cat42Rel.ParticipanteCnpjCpf," + Chr(13)
    SQL = SQL + "         Cat42Rel.Produto," + Chr(13)
    SQL = SQL + "         Cat42Rel.Ean," + Chr(13)
    SQL = SQL + "         Cat42Rel.Ncm," + Chr(13)
    SQL = SQL + "         Cat42Rel.AliqinternaIcms," + Chr(13)
    SQL = SQL + "         Cat42Rel.Cest," + Chr(13)
    SQL = SQL + "         Cat42Rel.Qt_Prod_St_ComP," + Chr(13)
    SQL = SQL + "         Cat42Rel.Vr_Icms_St_ComP," + Chr(13)
    SQL = SQL + "         Cat42Rel.Vr_Fem_St_ComP," + Chr(13)
    SQL = SQL + "         Cat42Rel.Qt_Prod_St_REst," + Chr(13)
    SQL = SQL + "         Cat42Rel.Vr_Icms_St_REst," + Chr(13)
    SQL = SQL + "         Cat42Rel.Vr_Fem_St_REst," + Chr(13)
    SQL = SQL + "         CadProduto.Nome," + Chr(13)
    SQL = SQL + "         WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "         CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "         CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_Cat42Rel Cat42Rel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE Cat42Rel.CodigoProduto = CadProduto.Codigo" + Chr(13)
    SQL = SQL + " AND   Cat42Rel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   Cat42Rel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + " Cat42Rel.Empresa ASC" + Chr(13)
End Sub
Private Sub CmdOk_Click()
    '****************************************************************************************************************************
    Dim Numeral                                                                As Integer
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblNavegacao.Visible = True
    '****************************************************************************************************************************
    Arq = TxtCaminho + "Cat42_" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYYYY") + "." + LCase("Txt")
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_Cat42Tmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_Cat42Tmp AS" + Chr(13)
    SQL = SQL + " SELECT 'G' AS Tipo,G.Registro,G.DocumentoEmitente AS Participante,I.Produto" + Chr(13)
    SQL = SQL + " FROM   EstGems G,EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND    NVL(I.ValorIcmsSt,0)> 0" + Chr(13)
    SQL = SQL + " AND    G.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT 'P' AS Tipo,V.Registro,V.Destinatario AS Participante,I.Produto" + Chr(13)
    SQL = SQL + " FROM   VendaPedido V,VendaPedidoItem I" + Chr(13)
    SQL = SQL + " WHERE  V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND    V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND    NVL(I.ValorIcmsSt,0) + NVL(I.ValorIcms_St,0) > 0" + Chr(13)
    SQL = SQL + " AND    SUBSTR(I.Cfop,2,3)= '411'" + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT 'X' AS Tipo,G.Registro,G.DocumentoEmitente AS Participante,I.Produto" + Chr(13)
    SQL = SQL + " FROM   EstGems G,EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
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
    Registro_0000
    '****************************************************************************************************************************
    Registro_0150
    '****************************************************************************************************************************
    Registro_0200
    '****************************************************************************************************************************
    Registro_0205
    '****************************************************************************************************************************
    Registro_1050
    '****************************************************************************************************************************
    Registro_1100
    '****************************************************************************************************************************
    Registro_1200
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    LblNavegacao.Caption = "": DoEvents
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    LblNavegacao.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0000()
    '****************************************************************************************************************************
    LblNavegacao.Caption = "0000-EMPRESA": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " E.Nome                     AS Nome," + Chr(13)
    If UsuarioBanco = "ORACLE" Then
        SQL = SQL + " TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(E.Cnpj ,'.',''),'-',''),'/',''),0),'00000000000000')) AS Cnpj," + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + " E.Cnpj AS Cnpj," + Chr(13)
    End If
    SQL = SQL + " E.Ie                       AS Ie," + Chr(13)
    SQL = SQL + " REPLACE(M.Codigo,'-','') AS CodigoMunicipio" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " CadEmpresa E," + Chr(13)
    SQL = SQL + " Cep C," + Chr(13)
    SQL = SQL + " CadMunicipio M" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   E.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   C.Nome = M.Nome" + Chr(13)
    SQL = SQL + " AND   C.Uf = M.Uf" + Chr(13)
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Print #1, "0000"; "|";                                                                                                                            '01-Registro
    Print #1, Format(TblWorkEmp("Data"), "MMYYYY"); "|";                                                                                              '02-Periodo
    Print #1, MTrimDos(TblConsEmp("Nome")); "|";                                                                                                      '03-Empresa
    Print #1, TblConsEmp("Cnpj"); "|";                                                                                                                '04-Cnpj
    Print #1, TblConsEmp("Ie"); "|";                                                                                                                  '05-Ie
    Print #1, TblConsEmp("CodigoMunicipio"); "|";                                                                                                     '06-Codmunicipio
    Print #1, "01"; "|";                                                                                                                              '07-Versãolayout
    If OptRemessa(0).Value = True Then
       Print #1, "00"                                                                                                                                 '08-Finalidade
    End If
    If OptRemessa(1).Value = True Then
       Print #1, "01"
    End If
    If OptRemessa(2).Value = True Then
       Print #1, "02"
    End If
    '****************************************************************************************************************************
    Set TblConsEmp = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0150()
    '****************************************************************************************************************************
    LblNavegacao.Caption = "0150-PARTICIPANTES": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT DISTINCT *" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "(" + Chr(13)
    SQL = SQL + "      SELECT P.Pessoas                                                                                 AS Participante," + Chr(13)
    SQL = SQL + "      F.Razao                                                                                          AS Nome," + Chr(13)
    SQL = SQL + "      C.Pais                                                                                           AS Pais," + Chr(13)
    SQL = SQL + "      F.FisJur                                                                                         AS FisJur," + Chr(13)
    If UsuarioBanco = "ORACLE" Then
        SQL = SQL + "      TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(F.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000')) AS CnpjCpf," + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + "      F.CnpjCpf AS CnpjCpf," + Chr(13)
    End If
    SQL = SQL + "      DECODE(F.IeRg,'ISENTO','',F.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + "      REPLACE(M.Codigo,'-','') AS CodigoMunicipio" + Chr(13)
    SQL = SQL + "      FROM CodPessoas P," + Chr(13)
    SQL = SQL + "           CadFornecedor F," + Chr(13)
    SQL = SQL + "           Cep C," + Chr(13)
    SQL = SQL + "           CadMunicipio M," + Chr(13)
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_Cat42Tmp T" + Chr(13)
    SQL = SQL + "      WHERE F.Codigo = T.Participante" + Chr(13)
    SQL = SQL + "      AND   F.Cep = C.Codigo" + Chr(13)
    SQL = SQL + "      AND   C.Nome = M.Nome" + Chr(13)
    SQL = SQL + "      AND   C.UF = M.UF" + Chr(13)
    SQL = SQL + "      AND   P.Codigo = T.Participante" + Chr(13)
    SQL = SQL + "      AND   T.Tipo = 'G'" + Chr(13)
    SQL = SQL + "      AND   P.Tipo = 'FOR'" + Chr(13)
    SQL = SQL + "      AND   M.Nome<>'NÃO CADASTRADO'" + Chr(13)
    SQL = SQL + "      UNION" + Chr(13)
    SQL = SQL + "      SELECT P.Pessoas AS Participante," + Chr(13)
    SQL = SQL + "      D.NomeFat AS Nome," + Chr(13)
    SQL = SQL + "      C.Pais                                                                                           AS Pais," + Chr(13)
    SQL = SQL + "      D.FisJur                                                                                         AS FisJur," + Chr(13)
    If UsuarioBanco = "ORACLE" Then
        SQL = SQL + "      TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(D.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000')) AS CnpjCpf," + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + "      D.CnpjCpf AS CnpjCpf," + Chr(13)
    End If
    SQL = SQL + "      DECODE(D.IeRg,'ISENTO','',D.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + "      REPLACE(M.Codigo,'-','') AS CodigoMunicipio" + Chr(13)
    SQL = SQL + "      FROM CodPessoas P," + Chr(13)
    SQL = SQL + "           CadDestinatario D," + Chr(13)
    SQL = SQL + "           Cep C," + Chr(13)
    SQL = SQL + "           CadMunicipio M," + Chr(13)
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_Cat42Tmp T" + Chr(13)
    SQL = SQL + "      WHERE D.Codigo = T.Participante" + Chr(13)
    SQL = SQL + "      AND   P.Codigo = T.Participante" + Chr(13)
    SQL = SQL + "      AND   D.Cep = C.Codigo" + Chr(13)
    SQL = SQL + "      AND   C.Nome = M.Nome" + Chr(13)
    SQL = SQL + "      AND   C.UF = M.UF" + Chr(13)
    SQL = SQL + "      AND   T.Tipo = 'P'" + Chr(13)
    SQL = SQL + "      AND   P.Tipo = 'DES'" + Chr(13)
    SQL = SQL + "      AND   M.Nome<>'NÃO CADASTRADO'" + Chr(13)

    SQL = SQL + "      UNION" + Chr(13)
    
    SQL = SQL + " SELECT DISTINCT P.Pessoas AS Participante," + Chr(13)
    SQL = SQL + "     D.NomeFat AS Nome," + Chr(13)
    SQL = SQL + "     C.Pais AS Pais," + Chr(13)
    SQL = SQL + "     D.FisJur AS FisJur," + Chr(13)
    If UsuarioBanco = "ORACLE" Then
        SQL = SQL + "     TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(D.CnpjCpf, '.', ''), '-', ''), '/', ''), 0), '00000000000000')) AS CnpjCpf," + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + "      D.CnpjCpf AS CnpjCpf," + Chr(13)
    End If
    SQL = SQL + "     DECODE(D.IeRg, 'Isento', '', D.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + "     REPLACE(M.Codigo, '-', '') AS CodigoMunicipio" + Chr(13)
    SQL = SQL + " FROM   CodPessoas P," + Chr(13)
    SQL = SQL + "        CadDestinatario D," + Chr(13)
    SQL = SQL + "        Cep C," + Chr(13)
    SQL = SQL + "        CadMunicipio M," + Chr(13)
    SQL = SQL + "        VendaPedido V," + Chr(13)
    SQL = SQL + "        VendaPedidoItem I" + Chr(13)
    SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   P.Codigo = D.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Codigo = V.Destinatario" + Chr(13)
    SQL = SQL + " AND   SUBSTR(V.ChaveNfe, 7, 2) || '.' || SUBSTR(V.ChaveNfe, 9, 3) || '.' || SUBSTR(V.ChaveNfe, 12, 3) || '/' || SUBSTR(V.ChaveNfe, 15, 4) || '-' || SUBSTR(V.ChaveNfe, 19, 2) = D.CnpjCpf" + Chr(13)
    SQL = SQL + " AND   D.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   C.Nome = M.Nome" + Chr(13)
    SQL = SQL + " AND   C.Uf = M.Uf" + Chr(13)
    SQL = SQL + " AND   P.Tipo = 'DES'" + Chr(13)
    SQL = SQL + " AND   M.Nome<>'NÃO CADASTRADO'" + Chr(13)
    SQL = SQL + " AND   (" + Chr(13)
    SQL = SQL + "         V.Registro," + Chr(13)
    SQL = SQL + "         I.Produto" + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + "         IN     (" + Chr(13)
    SQL = SQL + "                 SELECT Registro," + Chr(13)
    SQL = SQL + "                 Produto" + Chr(13)
    SQL = SQL + "                 FROM   " + "T" + UsuarioCodigo + "_Cat42Tmp" + Chr(13)
    SQL = SQL + "                 WHERE Tipo = 'P'" + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND   V.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   (" + Chr(13)
    SQL = SQL + "         P.Pessoas," + Chr(13)
    If UsuarioBanco = "ORACLE" Then
        SQL = SQL + "         TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(D.CnpjCpf, '.', ''), '-', ''), '/', ''), 0), '00000000000000'))" + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + "      D.CnpjCpf," + Chr(13)
    End If
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + "         IN     (" + Chr(13)
    SQL = SQL + "                 SELECT MIN(Participante) AS Participante," + Chr(13)
    If UsuarioBanco = "ORACLE" Then
       SQL = SQL + "                 TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(CnpjCpf, '.', ''), '-', ''), '/', ''), 0), '00000000000000')) AS CnpjCpf" + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + "                CnpjCpf AS CnpjCpf," + Chr(13)
    End If
    SQL = SQL + "         FROM" + Chr(13)
    SQL = SQL + "                 (" + Chr(13)
    SQL = SQL + "                 SELECT DISTINCT P.Pessoas AS Participante," + Chr(13)
    SQL = SQL + "                 D.NomeFat AS Nome," + Chr(13)
    SQL = SQL + "                 C.Pais AS Pais," + Chr(13)
    SQL = SQL + "                 D.FisJur AS FisJur," + Chr(13)
    SQL = SQL + "                 D.CnpjCpf," + Chr(13)
    SQL = SQL + "                 DECODE(D.IeRg, 'Isento', '', D.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + "                 REPLACE(M.Codigo, '-', '') AS CodigoMunicipio" + Chr(13)
    SQL = SQL + "                 FROM   CodPessoas P," + Chr(13)
    SQL = SQL + "                 CadDestinatario D," + Chr(13)
    SQL = SQL + "                 Cep C," + Chr(13)
    SQL = SQL + "                 CadMunicipio M," + Chr(13)
    SQL = SQL + "                 VendaPedido V," + Chr(13)
    SQL = SQL + "                 VendaPedidoItem I" + Chr(13)
    SQL = SQL + "                 WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                 AND   P.Codigo = D.Codigo" + Chr(13)
    SQL = SQL + "                 AND   P.Codigo = V.Destinatario" + Chr(13)
    SQL = SQL + "                 AND   SUBSTR(V.ChaveNfe, 7, 2) || '.' || SUBSTR(V.ChaveNfe, 9, 3) || '.' || SUBSTR(V.ChaveNfe, 12, 3) || '/' || SUBSTR(V.ChaveNfe, 15, 4) || '-' || SUBSTR(V.ChaveNfe, 19, 2) = D.CnpjCpf" + Chr(13)
    SQL = SQL + "                 AND   D.Cep = C.Codigo" + Chr(13)
    SQL = SQL + "                 AND   C.Nome = M.Nome" + Chr(13)
    SQL = SQL + "                 AND   C.Uf = M.Uf" + Chr(13)
    SQL = SQL + "                 AND   P.Tipo = 'DES'" + Chr(13)
    SQL = SQL + "                 AND   M.Nome<>'NÃO CADASTRADO'" + Chr(13)
    SQL = SQL + "                 AND   (" + Chr(13)
    SQL = SQL + "                 V.Registro," + Chr(13)
    SQL = SQL + "                 I.Produto" + Chr(13)
    SQL = SQL + "                     )" + Chr(13)
    SQL = SQL + "                     IN     (" + Chr(13)
    SQL = SQL + "                             SELECT Registro," + Chr(13)
    SQL = SQL + "                             Produto" + Chr(13)
    SQL = SQL + "                             FROM   " + "T" + UsuarioCodigo + "_Cat42Tmp" + Chr(13)
    SQL = SQL + "                             WHERE Tipo = 'P'" + Chr(13)
    SQL = SQL + "                             )" + Chr(13)
    SQL = SQL + "                 AND   V.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + "                 ) A" + Chr(13)
    SQL = SQL + "                 GROUP BY CNPJCPF" + Chr(13)
    SQL = SQL + "                 ) " + Chr(13)
    
    SQL = SQL + "      UNION" + Chr(13)
    
    SQL = SQL + " SELECT DISTINCT P.Pessoas AS Participante," + Chr(13)
    SQL = SQL + "     F.Razao AS Nome," + Chr(13)
    SQL = SQL + "     C.Pais AS Pais," + Chr(13)
    SQL = SQL + "     F.FisJur AS FisJur," + Chr(13)
    If UsuarioBanco = "ORACLE" Then
        SQL = SQL + "     TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(F.CnpjCpf, '.', ''), '-', ''), '/', ''), 0), '00000000000000')) AS CnpjCpf," + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + "      F.CnpjCpf AS CnpjCpf," + Chr(13)
    End If
    SQL = SQL + "     DECODE(F.IeRg, 'Isento', '', F.IeRg) AS IeRg," + Chr(13)
    SQL = SQL + "     REPLACE(M.Codigo, '-', '') AS CodigoMunicipio" + Chr(13)
    SQL = SQL + " FROM   CodPessoas P," + Chr(13)
    SQL = SQL + "        CadFornecedor F," + Chr(13)
    SQL = SQL + "        Cep C," + Chr(13)
    SQL = SQL + "        CadMunicipio M," + Chr(13)
    SQL = SQL + "        EstGems G," + Chr(13)
    SQL = SQL + "        EstGemsItem I" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   P.Codigo = F.Codigo" + Chr(13)
    SQL = SQL + " AND   SUBSTR(G.ChaveNfe, 7, 2) || '.' || SUBSTR(G.ChaveNfe, 9, 3) || '.' || SUBSTR(G.ChaveNfe, 12, 3) || '/' || SUBSTR(G.ChaveNfe, 15, 4) || '-' || SUBSTR(G.ChaveNfe, 19, 2) = F.CnpjCpf" + Chr(13)
    SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   C.Nome = M.Nome" + Chr(13)
    SQL = SQL + " AND   C.Uf = M.Uf" + Chr(13)
    SQL = SQL + " AND   P.Tipo = 'FOR'" + Chr(13)
    SQL = SQL + " AND   M.Nome<>'NÃO CADASTRADO'" + Chr(13)
    SQL = SQL + " AND(G.Registro,I.Produto) IN (SELECT Registro,Produto" + Chr(13)
    SQL = SQL + "                               FROM " + "T" + UsuarioCodigo + "_Cat42Tmp" + Chr(13)
    SQL = SQL + "                               WHERE Tipo = 'G'" + Chr(13)
    SQL = SQL + "                              )" + Chr(13)
    SQL = SQL + " AND   G.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " AND P.Codigo = G.DocumentoEmitente" + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT DISTINCT CP.Pessoas AS Participante," + Chr(13)
    SQL = SQL + "        CD.Nomefat  AS Nome," + Chr(13)
    SQL = SQL + "        CEP.Pais AS Pais," + Chr(13)
    SQL = SQL + "        CD.Fisjur AS FisJur," + Chr(13)
    If UsuarioBanco = "ORACLE" Then
        SQL = SQL + "     TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(CD.CnpjCpf, '.', ''), '-', ''), '/', ''), 0), '00000000000000')) AS CnpjCpf," + Chr(13)
    End If
    If UsuarioBanco = "PG" Then
        SQL = SQL + "      CD.CnpjCpf AS CnpjCpf," + Chr(13)
    End If
    SQL = SQL + "        DECODE(CD.Ierg, 'Isento', '', CD.Ierg) AS Ierg," + Chr(13)
    SQL = SQL + "        REPLACE(CM.Codigo, '-', '') AS CodigoMunicipio" + Chr(13)
    SQL = SQL + "   FROM VendaPedido V," + Chr(13)
    SQL = SQL + "        CadEmpresa CE," + Chr(13)
    SQL = SQL + "        CadDestinatario CD," + Chr(13)
    SQL = SQL + "        CodPessoas CP," + Chr(13)
    SQL = SQL + "        Cep," + Chr(13)
    SQL = SQL + "        CadMunicipio CM" + Chr(13)
    SQL = SQL + "  WHERE V.Empresa = CE.Codigo" + Chr(13)
    SQL = SQL + "    AND CD.Cnpjcpf = CE.Cnpj" + Chr(13)
    SQL = SQL + "    AND CP.PESSOAS IN (SELECT Loja FROM VinculoEmpresa)" + Chr(13)
    SQL = SQL + "    AND CP.Codigo = CD.Codigo" + Chr(13)
    SQL = SQL + "    AND CP.Tipo = 'DES'" + Chr(13)
    SQL = SQL + "    AND CD.Cep = CEP.Codigo" + Chr(13)
    SQL = SQL + "    AND CEP.Nome = CM.Nome" + Chr(13)
    SQL = SQL + "    AND CEP.UF = CM.UF" + Chr(13)
    SQL = SQL + "    AND V.Registro in (SELECT Registro FROM " + "T" + UsuarioCodigo + "_Cat42Tmp )" + Chr(13)
    SQL = SQL + "    AND V.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + ") Z" + Chr(13)
    SQL = SQL + " ORDER BY Participante" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsPar = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsPar.EOF) Then
        TblConsPar.MoveFirst
        While Not (TblConsPar.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Print #1, "0150"; "|";                                                                                                                    '01-Registro
            Print #1, Trim(TblConsPar("Participante")); "|";                                                                                          '02-Cod_Participante
            Print #1, MTrimDos(TblConsPar("Nome")); "|";                                                                                              '03-Nome
            Print #1, TblConsPar("Pais"); "|";                                                                                                        '04-Pais
            If TblConsPar("FisJur") = "J" Then
                Print #1, TblConsPar("CnpjCpf"); "|";                                                                                                 '05-Cnpj
            Else
                Print #1, "|";
            End If
            If TblConsPar("FisJur") = "F" Then
                Print #1, Right(TblConsPar("CnpjCpf"), 11); "|";                                                                                      '06-Cpf
            Else
                Print #1, "|";
            End If
            Print #1, TblConsPar("IeRg"); "|";                                                                                                        '07-Ie
            Print #1, TblConsPar("CodigoMunicipio")                                                                                                   '08-Codigomunicipio
            '********************************************************************************************************************
            TblConsPar.MoveNext
        Wend
    End If
    Set TblConsPar = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0200()
    '****************************************************************************************************************************
    LblNavegacao.Caption = "0200-PRODUTOS": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_AliquotaInternaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_AliquotaInternaTmp AS" + Chr(13)
    SQL = SQL + "  SELECT P.Codigo," + Chr(13)
    SQL = SQL + "  P.Nome," + Chr(13)
    SQL = SQL + "  Al.Aliquota," + Chr(13)
    SQL = SQL + "  Al.Reducao," + Chr(13)
    SQL = SQL + "  ROUND(Al.Aliquota * (1 - Al.Reducao / 100) ,2) AS AliquotaInterna" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".Produtos P " + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Produtos_Impostos Pi" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Figura_Fiscal_Grade Ffg" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Grade_Tributaria GT" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Pessoas Pe" + Chr(13)
    SQL = SQL + "       ," + CaminhoSistemaTerceiros + ".Aliquota Al" + Chr(13)
    SQL = SQL + "  WHERE      P.Codigo = Pi.Codigo" + Chr(13)
    SQL = SQL + "  AND        P.InAtivo = 'N'" + Chr(13)
    SQL = SQL + "  AND        Pi.Loja IN  (SELECT V.Codigo" + Chr(13)
    SQL = SQL + "                          FROM " + CaminhoSistemaTerceiros + ".Vi_Loja V," + Chr(13)
    SQL = SQL + "                          VinculoEmpresa L" + Chr(13)
    SQL = SQL + "                          WHERE V.NumeroLoja = TO_NUMBER(L.Empresa) " + Chr(13)
    SQL = SQL + "                          AND   L.Codigo  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                          ) " + Chr(13)
    SQL = SQL + "  AND        Ffg.ChaveFigura = Pi.FiguraFiscal" + Chr(13)
    SQL = SQL + "  AND        GT.Chave = Ffg.Grade" + Chr(13)
    SQL = SQL + "  AND        GT.Tipo = 'S'" + Chr(13)
    SQL = SQL + "  AND        Pe.Codigo = Pi.Loja" + Chr(13)
    SQL = SQL + "  AND        Pe.Loja = 'S'" + Chr(13)
    SQL = SQL + "  AND        Pe.TipoGrade = GT.TipoGrade" + Chr(13)
    SQL = SQL + "  AND        Pe.Estado = GT.Uf_Origem" + Chr(13)
    SQL = SQL + "  AND        Pe.Estado = GT.Uf_Destino" + Chr(13)
    SQL = SQL + "  AND        Al.Codigo = GT.Aliquota" + Chr(13)
    SQL = SQL + "  AND        Pi.Icms = 'F'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_AliquotaInternaTmp ON " + "T" + UsuarioCodigo + "_AliquotaInternaTmp (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT DISTINCT *" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "(" + Chr(13)
    SQL = SQL + "      SELECT P.Codigo AS Codigo," + Chr(13)
    SQL = SQL + "      P.Referencia AS Produto," + Chr(13)
    SQL = SQL + "      P.NomeComplementar AS Nome," + Chr(13)
    SQL = SQL + "      P.Unidade," + Chr(13)
    SQL = SQL + "      DECODE(P.Ean,'0000000000000',P.Ean13,Ean) AS Ean," + Chr(13)
    SQL = SQL + "      P.Dip AS Ncm," + Chr(13)
    SQL = SQL + "      A.AliquotaInterna AS AliqInternaIcms," + Chr(13)
    SQL = SQL + "      P.Cest" + Chr(13)
    SQL = SQL + "      FROM CadProduto P," + Chr(13)
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_Cat42Tmp T," + Chr(13)
    SQL = SQL + "           " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqIcms" + Link + " V," + Chr(13)
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_AliquotaInternaTmp A" + Chr(13)
    SQL = SQL + "      WHERE P.Codigo = T.Produto" + Chr(13)
    SQL = SQL + "      AND   TO_NUMBER(P.Referencia) = V.Produto" + Chr(13)
    SQL = SQL + "      AND   TO_NUMBER(P.Referencia) = A.Codigo (+)" + Chr(13)
    SQL = SQL + "      UNION" + Chr(13)
    SQL = SQL + "      SELECT P.Codigo AS Codigo," + Chr(13)
    SQL = SQL + "      P.Referencia AS Produto," + Chr(13)
    SQL = SQL + "      P.NomeComplementar AS Nome," + Chr(13)
    SQL = SQL + "      P.Unidade," + Chr(13)
    SQL = SQL + "      DECODE(P.Ean,'0000000000000',P.Ean13,Ean) AS Ean," + Chr(13)
    SQL = SQL + "      P.Dip AS Ncm," + Chr(13)
    SQL = SQL + "      A.AliquotaInterna AS AliqInternaIcms," + Chr(13)
    SQL = SQL + "      P.Cest" + Chr(13)
    SQL = SQL + "      FROM CadProduto P," + Chr(13)
    SQL = SQL + "           LivEstInv L," + Chr(13)
    SQL = SQL + "           LivEstInvItem I," + Chr(13)
    SQL = SQL + "           " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqIcms" + Link + " V," + Chr(13)
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_AliquotaInternaTmp A" + Chr(13)
    SQL = SQL + "      WHERE L.Registro =  I.Registro" + Chr(13)
    SQL = SQL + "      AND   TO_NUMBER(P.Referencia) = V.Produto" + Chr(13)
    SQL = SQL + "      AND   TO_NUMBER(P.Referencia) = A.Codigo (+)" + Chr(13)
    SQL = SQL + "      AND   P.Referencia = A.Codigo (+)" + Chr(13)
    SQL = SQL + "      AND   L.InvMesTp = 'C'" + Chr(13)
    SQL = SQL + "      AND   P.Codigo = I.Produto" + Chr(13)
    SQL = SQL + "      AND   L.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + ")" + Chr(13)
    SQL = SQL + " ORDER BY Produto" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsPro = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsPro.EOF) Then
        TblConsPro.MoveFirst
        While Not (TblConsPro.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Print #1, "0200"; "|";                                                                                                                    '01-Registro
            Print #1, TblConsPro("Produto"); "|";                                                                                                     '02-Codigo do Item
            Print #1, MTrimDos(TblConsPro("Nome")); "|";                                                                                              '03-Descr do Item
            Print #1, TblConsPro("Ean"); "|";                                                                                                         '04-Codigo de Barra
            Print #1, MTrimDos(TblConsPro("Unidade")); "|";                                                                                           '05-Unidade
            Print #1, TblConsPro("Ncm"); "|";                                                                                                         '06-Ncm
            Print #1, Trim(PFormat(TblConsPro("AliqInternaIcms"), "999#,##")); "|";                                                                   '07-Aliquota de Icms
            Print #1, TblConsPro("Cest")                                                                                                              '08-Cest
            '********************************************************************************************************************
            TblConsPro.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblConsPro = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub Registro_0205()
    '****************************************************************************************************************************
    LblNavegacao.Caption = "0205 - PRODUTOS ALTERADOS": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT DISTINCT * " + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT P.Referencia AS Referencia , V.* " + Chr(13)
    SQL = SQL + "       FROM (" + Chr(13)
    SQL = SQL + "             SELECT Codigo , DescAnterior FROM   SPED0205" + Chr(13)
    SQL = SQL + "             WHERE  Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "             AND    DescAnterior IS NOT NULL" + Chr(13)
    SQL = SQL + "             AND    Codigo IN (" + Chr(13)
    SQL = SQL + "                               SELECT P.Codigo" + Chr(13)
    SQL = SQL + "                               FROM   CadProduto P , " + Chr(13)
    SQL = SQL + "                                    " + "T" + UsuarioCodigo + "_Cat42Tmp T , " + Chr(13)
    SQL = SQL + "                                    " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqIcms" + Link + " V" + Chr(13)
    SQL = SQL + "                               WHERE  P.Codigo = T.Produto" + Chr(13)
    SQL = SQL + "                               AND    TO_NUMBER (P.Referencia)= V.Produto" + Chr(13)
    SQL = SQL + "                               UNION" + Chr(13)
    SQL = SQL + "                               SELECT P.Codigo" + Chr(13)
    SQL = SQL + "                               FROM   CadProduto P , " + Chr(13)
    SQL = SQL + "                                    LivEstInv L , " + Chr(13)
    SQL = SQL + "                                    LivEstInvItem I , " + Chr(13)
    SQL = SQL + "                                    " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqIcms" + Link + " V" + Chr(13)
    SQL = SQL + "                               WHERE  L.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                               AND    TO_NUMBER (P.Referencia)= V.Produto" + Chr(13)
    SQL = SQL + "                               AND    L.InvMesTp = 'C'" + Chr(13)
    SQL = SQL + "                               AND    P.Codigo = I.Produto" + Chr(13)
    SQL = SQL + "                               AND    L.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                              )" + Chr(13)
    SQL = SQL + "            )V , " + Chr(13)
    SQL = SQL + "       CadProduto P" + Chr(13)
    SQL = SQL + "       WHERE  V.Codigo = P.Codigo" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " ORDER BY Referencia" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons205 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons205.EOF) Then
        TblCons205.MoveFirst
        While Not (TblCons205.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Print #1, "0205"; "|";                                                                                                                    '01 - Registro
            Print #1, TblCons205("Referencia"); "|";                                                                                                  '02 - Codigo do Item
            Print #1, TblCons205("Referencia"); "|";                                                                                                  '03 - Cod.Anterior
            Print #1, MTrimDos(Trim(MNull(TblCons205("DescAnterior"))))                                                                               '04 - Descrição Anterior
            '********************************************************************************************************************
            TblCons205.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblCons205 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub Registro_1050()
    '****************************************************************************************************************************
    LblNavegacao.Caption = "1050-REGISTRO DE SALDOS": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Empresa" + Chr(13)
    SQL = SQL + " FROM VinculoEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    EmpSuperus = TblConsEmp("Empresa")
    Set TblConsEmp = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT DISTINCT *" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "(" + Chr(13)
    SQL = SQL + "      SELECT P.Referencia AS Produto" + Chr(13)
    SQL = SQL + "      FROM CadProduto P," + Chr(13)
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_Cat42Tmp T," + Chr(13)
    SQL = SQL + "           " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqIcms" + Link + " V" + Chr(13)
    SQL = SQL + "      WHERE P.Codigo = T.Produto" + Chr(13)
    SQL = SQL + "      AND   TO_NUMBER(P.Referencia)= V.Produto" + Chr(13)
    SQL = SQL + "      UNION" + Chr(13)
    SQL = SQL + "      SELECT P.Referencia AS Produto" + Chr(13)
    SQL = SQL + "      FROM CadProduto P," + Chr(13)
    SQL = SQL + "           LivEstInv L," + Chr(13)
    SQL = SQL + "           LivEstInvItem I," + Chr(13)
    SQL = SQL + "           " + CaminhoSistemaTerceiros + ".VI_SL_Produtos_AliqIcms" + Link + " V" + Chr(13)
    SQL = SQL + "      WHERE L.Registro =  I.Registro" + Chr(13)
    SQL = SQL + "      AND   TO_NUMBER(P.Referencia)= V.Produto" + Chr(13)
    SQL = SQL + "      AND   L.InvMesTp = 'C'" + Chr(13)
    SQL = SQL + "      AND   P.Codigo = I.Produto" + Chr(13)
    SQL = SQL + "      AND   L.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + ")" + Chr(13)
    SQL = SQL + " ORDER BY Produto" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblConsPro = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsPro.EOF) Then
        TblConsPro.MoveFirst
        While Not (TblConsPro.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + "        Data," + Chr(13)
            SQL = SQL + "        SUM (SaldoInicial)  AS SaldoInicial," + Chr(13)
            SQL = SQL + "        SUM (SaldoFinal)  AS SaldoFinal," + Chr(13)
            SQL = SQL + "        Max (PrecoVenda)  AS PrecoVenda," + Chr(13)
            SQL = SQL + "        TRUNC (Max (ValorEfetivo) , 4)  AS ValorEfetivo," + Chr(13)
            SQL = SQL + "        Max (AliquotaSaida)  AS AliquotaSaida" + Chr(13)
            SQL = SQL + " FROM  (" + Chr(13)
            SQL = SQL + "        SELECT Datas.Dia AS Data," + Chr(13)
            SQL = SQL + "        " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " ," + Chr(13)
            SQL = SQL + "        NVL ((SELECT CASE" + Chr(13)
            SQL = SQL + "                         WHEN TO_DATE (P.Dia)  > P.UltData" + Chr(13)
            SQL = SQL + "                             THEN SaldoFinal" + Chr(13)
            SQL = SQL + "                             ELSE SaldoInicial" + Chr(13)
            SQL = SQL + "                         END" + Chr(13)
            SQL = SQL + "              FROM  " + CaminhoSistemaTerceiros + ".Resumo_Diario_Estoque" + Chr(13)
            SQL = SQL + "              WHERE Data = P.UltData" + Chr(13)
            SQL = SQL + "              AND   Codigo = P.Codigo" + Chr(13)
            SQL = SQL + "              AND   Loja = P.Loja), 0) AS SaldoInicial," + Chr(13)
            SQL = SQL + "        NVL ((SELECT SaldoFinal" + Chr(13)
            SQL = SQL + "              FROM " + CaminhoSistemaTerceiros + ".Resumo_Diario_Estoque" + Chr(13)
            SQL = SQL + "              WHERE Data = P.UltData" + Chr(13)
            SQL = SQL + "              AND   Codigo = P.Codigo" + Chr(13)
            SQL = SQL + "              AND   Loja = P.Loja) , 0) AS SaldoFinal," + Chr(13)
            SQL = SQL + "        NVL ((SELECT  (Ei.BaseCalculoSubStituicao/Ei.Quantidade/Ean.Quantidade)" + Chr(13)
            SQL = SQL + "              FROM " + CaminhoSistemaTerceiros + ".Entradas_Itens Ei" + Chr(13)
            SQL = SQL + "                   ," + CaminhoSistemaTerceiros + ".Produtos_Ean Ean" + Chr(13)
            SQL = SQL + "              WHERE Ei.Embalagem = Ean.Chave" + Chr(13)
            SQL = SQL + "              AND   Ei.Codigo = P.Codigo" + Chr(13)
            SQL = SQL + "              AND   Ei.ChaveEntrada = (SELECT Max (Chave)" + Chr(13)
            SQL = SQL + "                                       FROM " + CaminhoSistemaTerceiros + ".Entradas E" + Chr(13)
            SQL = SQL + "                                       WHERE DataEntrada <= " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "                                       AND   E.Status = 'S'" + Chr(13)
            SQL = SQL + "                                       AND   EXISTS  (SELECT 1" + Chr(13)
            SQL = SQL + "                                                      FROM " + CaminhoSistemaTerceiros + ".Entradas_Itens" + Chr(13)
            SQL = SQL + "                                                      WHERE ChaveEntrada = E.Chave" + Chr(13)
            SQL = SQL + "                                                      AND   Codigo = P.Codigo" + Chr(13)
            SQL = SQL + "                                                     )" + Chr(13)
            SQL = SQL + "                                       AND   EXISTS  (SELECT 1" + Chr(13)
            SQL = SQL + "                                                      FROM " + CaminhoSistemaTerceiros + ".Operacoes_Entradas" + Chr(13)
            SQL = SQL + "                                                      WHERE Codigo = E.Operacao" + Chr(13)
            SQL = SQL + "                                                      AND   ((AtualizaCusto = 'S') OR (TipoNota IN ('P', 'C')))" + Chr(13)
            SQL = SQL + "                                                     )" + Chr(13)
            SQL = SQL + "                                       AND   E.DataEntrada = (SELECT Max (DataEntrada)" + Chr(13)
            SQL = SQL + "                                                              FROM " + CaminhoSistemaTerceiros + ".Entradas Ed" + Chr(13)
            SQL = SQL + "                                                              WHERE DataEntrada <= " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + "                                                              AND   Ed.Status = 'S'" + Chr(13)
            SQL = SQL + "                                                              AND   EXISTS  (SELECT 1" + Chr(13)
            SQL = SQL + "                                                                             FROM " + CaminhoSistemaTerceiros + ".Entradas_Itens" + Chr(13)
            SQL = SQL + "                                                                             WHERE ChaveEntrada = Ed.Chave" + Chr(13)
            SQL = SQL + "                                                                             AND   Codigo = P.Codigo" + Chr(13)
            SQL = SQL + "                                                                            )" + Chr(13)
            SQL = SQL + "                                                              AND   EXISTS  (SELECT 1" + Chr(13)
            SQL = SQL + "                                                                             FROM " + CaminhoSistemaTerceiros + ".Operacoes_Entradas" + Chr(13)
            SQL = SQL + "                                                                             WHERE Codigo = Ed.Operacao" + Chr(13)
            SQL = SQL + "                                                                             AND   ((AtualizaCusto = 'S') OR (TipoNota IN ('P', 'C')))" + Chr(13)
            SQL = SQL + "                                                                            )" + Chr(13)
            SQL = SQL + "                                                             )" + Chr(13)
            SQL = SQL + "                                      )" + Chr(13)
            SQL = SQL + "              AND   ROWNUM <= 1) , 0)  AS ValorEfetivo," + Chr(13)
            SQL = SQL + "        NVL ((SELECT PrecoVenda" + Chr(13)
            SQL = SQL + "              FROM " + CaminhoSistemaTerceiros + ".Resumo_Diario_Estoque" + Chr(13)
            SQL = SQL + "              WHERE Data = P.UltData" + Chr(13)
            SQL = SQL + "              AND   Codigo = P.Codigo" + Chr(13)
            SQL = SQL + "              AND    Loja = P.Loja) , 0)  AS PrecoVenda," + Chr(13)
            SQL = SQL + "        NVL (Alq.Aliquota, 0)  AS AliquotaSaida" + Chr(13)
            SQL = SQL + "        FROM  (SELECT  (" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " + (ROWNUM-1) )  Dia" + Chr(13)
            SQL = SQL + "               FROM DUAL Connect BY ROWNUM <= (" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "-" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " +1)" + Chr(13)
            SQL = SQL + "              )  Datas," + Chr(13)
            SQL = SQL + "            (SELECT Pe.Codigo," + Chr(13)
            SQL = SQL + "                    Pe.Loja," + Chr(13)
            SQL = SQL + "                    Datas.Dia," + Chr(13)
            SQL = SQL + "                    Max (Pe.Data)  AS UltData," + Chr(13)
            SQL = SQL + "                    " + CaminhoSistemaTerceiros + ".GetChaveGradetributaria (Pe.Codigo,Pe.Loja,'S')  AS ChaveGrade" + Chr(13)
            SQL = SQL + "                    FROM " + CaminhoSistemaTerceiros + ".Resumo_Diario_Estoque Pe," + Chr(13)
            SQL = SQL + "                              (SELECT  (" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " + (ROWNUM-1) )  Dia" + Chr(13)
            SQL = SQL + "                                 FROM DUAL Connect BY ROWNUM <= (" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "-" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " +1)" + Chr(13)
            SQL = SQL + "                                )  Datas" + Chr(13)
            SQL = SQL + "                    WHERE Pe.Data <= Datas.Dia" + Chr(13)
            SQL = SQL + "                    AND   Pe.Codigo = " + MSqlNum(TblConsPro("Produto")) + Chr(13)
            SQL = SQL + "                    AND   Pe.Loja IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                      FROM " + CaminhoSistemaTerceiros + ".Loja" + Chr(13)
            SQL = SQL + "                                      WHERE NumeroLoja = " + MSqlNum(EmpSuperus) + Chr(13)
            SQL = SQL + "                                      UNION" + Chr(13)
            SQL = SQL + "                                      SELECT Codigo" + Chr(13)
            SQL = SQL + "                                      FROM " + CaminhoSistemaTerceiros + ".Loja" + Chr(13)
            SQL = SQL + "                                      WHERE LojaNota IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                                         FROM " + CaminhoSistemaTerceiros + ".Loja" + Chr(13)
            SQL = SQL + "                                                         WHERE NumeroLoja = " + MSqlNum(EmpSuperus) + Chr(13)
            SQL = SQL + "                                                        )" + Chr(13)
            SQL = SQL + "                                      AND   StatusLoja <> 3" + Chr(13)
            SQL = SQL + "                                     )" + Chr(13)
            SQL = SQL + "                    GROUP BY Pe.Codigo," + Chr(13)
            SQL = SQL + "                             Pe.Loja," + Chr(13)
            SQL = SQL + "                             Datas.Dia" + Chr(13)
            SQL = SQL + "                   )  P, " + CaminhoSistemaTerceiros + ".Grade_Tributaria GT, " + CaminhoSistemaTerceiros + ".Aliquota Alq" + Chr(13)
            SQL = SQL + "        WHERE P.Dia(+) = Datas.Dia" + Chr(13)
            SQL = SQL + "        AND   GT.Chave(+) = P.ChaveGrade" + Chr(13)
            SQL = SQL + "        AND   Alq.Codigo(+) = GT.Aliquota" + Chr(13)
            SQL = SQL + "       )" + Chr(13)
            SQL = SQL + " GROUP BY Data" + Chr(13)
            SQL = SQL + " ORDER BY Data" + Chr(13)
            Set TblConsEst = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            TblConsEst.MoveFirst
            '********************************************************************************************************************
            Qtd_Inicial = TblConsEst("SaldoInicial")
            If Qtd_Inicial < 0 Then Qtd_Inicial = 0
            Icms_Tot_Inicial = Round(Qtd_Inicial * (TblConsEst("ValorEfetivo") - TblConsEst("PrecoVenda")) * TblConsEst("AliquotaSaida") / 100, 2)
            If Icms_Tot_Inicial < 0 Then Icms_Tot_Inicial = 0
            '********************************************************************************************************************
            TblConsEst.MoveLast
            '********************************************************************************************************************
            Qtd_Final = TblConsEst("SaldoFinal")
            If Qtd_Final < 0 Then Qtd_Final = 0
            Icms_Tot_Final = Round(Qtd_Final * (TblConsEst("ValorEfetivo") - TblConsEst("PrecoVenda")) * TblConsEst("AliquotaSaida") / 100, 2)
            If Icms_Tot_Final < 0 Then Icms_Tot_Final = 0
            '********************************************************************************************************************
            Set TblConsEst = Nothing
            '********************************************************************************************************************
            'If Icms_Tot_Inicial > 0 Or Icms_Tot_Final > 0 Then
            '********************************************************************************************************************
                Print #1, "1050"; "|";                                                                                                                    '01-Registro
                Print #1, TblConsPro("Produto"); "|";                                                                                                     '02-Codigo do Item
                Print #1, Trim(PFormat(Qtd_Inicial, "99999999#,###")); "|";                                                                               '03-Qtd_Inicial
                Print #1, Trim(PFormat(Icms_Tot_Inicial, "99999999#,##")); "|";                                                                           '04-Icms_Tot_Inicial
                Print #1, Trim(PFormat(Qtd_Final, "99999999#,###")); "|";                                                                                 '05-Qtd_Final
                Print #1, Trim(PFormat(Icms_Tot_Final, "99999999#,##"))                                                                                   '06-Icms_Tot_Final
            '********************************************************************************************************************
            'End If
            '********************************************************************************************************************
            TblConsPro.MoveNext
        Wend
    End If
    Set TblConsPro = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub Registro_1100()
    '****************************************************************************************************************************
    LblNavegacao.Caption = "1100-DOCUMENTOS ELETRONICOS": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "       G.ChaveNfe," + Chr(13)
    SQL = SQL + "       G.Data," + Chr(13)
    SQL = SQL + "       RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto) AS Sequencia," + Chr(13)
    SQL = SQL + "       '0' AS Indicador," + Chr(13)
    SQL = SQL + "       P.Referencia AS Produto," + Chr(13)
    SQL = SQL + "       I.Cfop," + Chr(13)
    SQL = SQL + "       I.Quantidade*I.Embalagem AS Quantidade," + Chr(13)
    SQL = SQL + "       I.ValorIcmsSt AS Icms," + Chr(13)
    SQL = SQL + "       0 AS Confronto," + Chr(13)
    SQL = SQL + "       '' AS Enquadramento" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + "      EstGemsItem I," + Chr(13)
    SQL = SQL + "      CadProduto P" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND(G.Registro,I.Produto) IN (SELECT Registro,Produto" + Chr(13)
    SQL = SQL + "                               FROM " + "T" + UsuarioCodigo + "_Cat42Tmp" + Chr(13)
    SQL = SQL + "                               WHERE Tipo = 'G'" + Chr(13)
    SQL = SQL + "                              )" + Chr(13)
    SQL = SQL + " AND   G.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " ORDER BY G.Data," + Chr(13)
    SQL = SQL + "          G.ChaveNfe," + Chr(13)
    SQL = SQL + "         RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto)" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons1100.EOF) Then
        TblCons1100.MoveFirst
        While Not (TblCons1100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Print #1, "1100"; "|";                                                                                                                    '01-Registro
            Print #1, TblCons1100("ChaveNfe"); "|";                                                                                                   '02-Chavenfe
            Print #1, Format(TblCons1100("Data"), "DDMMYYYY"); "|";                                                                                   '03-Data
            Print #1, Trim(PFormat(TblCons1100("Sequencia"), "999#")); "|";                                                                           '04-Num.Item
            Print #1, TblCons1100("Indicador"); "|";                                                                                                  '05-Indicador  0-Entrada 1-Saida
            Print #1, TblCons1100("Produto"); "|";                                                                                                    '06-Codigo do Item
            Print #1, TblCons1100("Cfop"); "|";                                                                                                       '07-Cfop
            Print #1, Trim(PFormat(TblCons1100("Quantidade"), "99999999#,###")); "|";                                                                 '08-Quantidade do Item
            Print #1, Trim(PFormat(TblCons1100("Icms"), "99999999#,##")); "|";                                                                        '09-Icms Total
            If TblCons1100("Indicador") = "0" Then
                Print #1, "|";                                                                                                                        '10-Valor Confronto
                Print #1,                                                                                                                             '11-Enquadramento Item
            Else
                Print #1, Trim(PFormat(TblCons1100("Confronto"), "99999999#,##")); "|";
                Print #1, Trim(MNull(TblCons1100("Enquadramento")))
            End If
            '********************************************************************************************************************
            TblCons1100.MoveNext
        Wend
    End If
    Set TblCons1100 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "       V.ChaveNfe," + Chr(13)
    SQL = SQL + "       V.DataPedido AS Data," + Chr(13)
    SQL = SQL + "       RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto) AS Sequencia," + Chr(13)
    SQL = SQL + "       '1' AS Indicador," + Chr(13)
    SQL = SQL + "       P.Referencia AS Produto," + Chr(13)
    SQL = SQL + "       I.Cfop," + Chr(13)
    SQL = SQL + "       I.Quantidade," + Chr(13)
    SQL = SQL + "       NVL(I.ValorIcmsSt,0) + NVL(I.ValorIcms_St,0) AS Icms," + Chr(13)
    SQL = SQL + "       I.ValorIcms AS Confronto," + Chr(13)
    SQL = SQL + "       '1' AS Enquadramento" + Chr(13)
    SQL = SQL + " FROM VendaPedido V," + Chr(13)
    SQL = SQL + "      VendaPedidoItem I," + Chr(13)
    SQL = SQL + "      CadProduto P" + Chr(13)
    SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND(V.Registro,I.Produto) IN (SELECT Registro,Produto" + Chr(13)
    SQL = SQL + "                               FROM " + "T" + UsuarioCodigo + "_Cat42Tmp" + Chr(13)
    SQL = SQL + "                               WHERE Tipo = 'P'" + Chr(13)
    SQL = SQL + "                              ) " + Chr(13)
    SQL = SQL + " AND   V.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " ORDER BY V.DataPedido," + Chr(13)
    SQL = SQL + "          V.ChaveNfe," + Chr(13)
    SQL = SQL + "         RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto)" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons1100.EOF) Then
        TblCons1100.MoveFirst
        While Not (TblCons1100.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Print #1, "1100"; "|";                                                                                                                    '01-Registro
            Print #1, TblCons1100("ChaveNfe"); "|";                                                                                                   '02-Chavenfe
            Print #1, Format(TblCons1100("Data"), "DDMMYYYY"); "|";                                                                                   '03-Data
            Print #1, Trim(PFormat(TblCons1100("Sequencia"), "999#")); "|";                                                                           '04-Num.Item
            Print #1, TblCons1100("Indicador"); "|";                                                                                                  '05-Indicador  0-Entrada 1-Saida
            Print #1, TblCons1100("Produto"); "|";                                                                                                    '06-Codigo do Item
            Print #1, TblCons1100("Cfop"); "|";                                                                                                       '07-Cfop
            Print #1, Trim(PFormat(TblCons1100("Quantidade"), "99999999#,###")); "|";                                                                 '08-Quantidade do Item
            If Right(TblCons1100("Cfop"), 3) = "411" Then
                Print #1, Trim(PFormat(TblCons1100("Confronto"), "99999999#,##")); "|";
            Else
                Print #1, "|";                                                                                                                            '09-Icms Total
            End If
            'Print #1, Trim(PFormat(TblCons1100("Icms"), "99999999#,##")); "|";
            If Right(TblCons1100("Cfop"), 3) = "411" Then
                Print #1, "|";
            Else
                Print #1, Trim(PFormat(TblCons1100("Confronto"), "99999999#,##")); "|";
            End If
            If Right(TblCons1100("Cfop"), 3) = "411" Then
                Print #1,
            Else
                If TblCons1100("Cfop") <> "5927" Then
                    If Left(TblCons1100("Cfop"), 1) = "5" Then
                        Print #1, Trim(MNull(TblCons1100("Enquadramento")))
                    Else
                        Print #1, "4"
                    End If
                Else
                    Print #1, "2"
                End If
            End If
            '********************************************************************************************************************
            TblCons1100.MoveNext
        Wend
    End If
    Set TblCons1100 = Nothing

    Termometro.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub Registro_1200()
    '****************************************************************************************************************************
    LblNavegacao.Caption = "1200-DOCUMENTOS NAO ELETRONICOS": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "       G.DocumentoEspecie," + Chr(13)
    SQL = SQL + "       G.DocumentoSerie," + Chr(13)
    SQL = SQL + "       G.Documento," + Chr(13)
    SQL = SQL + "       G.Data," + Chr(13)
    SQL = SQL + "       RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto) AS Sequencia," + Chr(13)
    SQL = SQL + "       '0' AS Indicador," + Chr(13)
    SQL = SQL + "       P.Referencia AS Produto," + Chr(13)
    SQL = SQL + "       I.Cfop," + Chr(13)
    SQL = SQL + "       I.Quantidade*I.Embalagem AS Quantidade," + Chr(13)
    SQL = SQL + "       I.ValorIcmsSt AS Icms," + Chr(13)
    SQL = SQL + "       0 AS Confronto," + Chr(13)
    SQL = SQL + "       '' AS Enquadramento" + Chr(13)
    SQL = SQL + " FROM EstGems G," + Chr(13)
    SQL = SQL + "      EstGemsItem I," + Chr(13)
    SQL = SQL + "      CadProduto P" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND(G.Registro,I.Produto) IN (SELECT Registro,Produto" + Chr(13)
    SQL = SQL + "                               FROM " + "T" + UsuarioCodigo + "_Cat42Tmp" + Chr(13)
    SQL = SQL + "                               WHERE Tipo = 'X'" + Chr(13)
    SQL = SQL + "                              )" + Chr(13)
    SQL = SQL + " AND   G.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + " ORDER BY G.Data," + Chr(13)
    SQL = SQL + "          G.ChaveNfe," + Chr(13)
    SQL = SQL + "         RANK()OVER(PARTITION BY I.Registro ORDER BY ROWNUM,I.Produto)" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons1200 = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons1200.EOF) Then
        TblCons1200.MoveFirst
        While Not (TblCons1200.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Print #1, "1200"; "|";                                                                                                                    '01-Registro
            Print #1, "|";                                                                                                                            '02-Participante
            If TblCons1200("DocumentoEspecie") = "NF" Then
                 Print #1, "01"; "|";                                                                                                                 '03-Modelo Documento
            Else
                 If TblCons1200("DocumentoEspecie") = "FE" Then
                     Print #1, "55"; "|";
                 Else
                     If TblCons1200("DocumentoEspecie") = "CT" Then
                         Print #1, "01"; "|";
                     Else
                         If TblCons1200("DocumentoEspecie") = "NP" Then
                             Print #1, "04"; "|";
                         Else
                             If TblCons1200("DocumentoEspecie") = "NA" Then
                                 Print #1, "1B"; "|";
                             Else
                                 Print #1, "00"; "|";
                             End If
                         End If
                     End If
                 End If
            End If
            Print #1, "|";                                                                                                                            '04-Num.Serie Ecf
            Print #1, TblCons1200("DocumentoSerie"); "|";                                                                                             '05-Documento Serie
            Print #1, TblCons1200("Documento"); "|";                                                                                                  '06-Documento
            Print #1, Trim(PFormat(TblCons1200("Sequencia"), "999#")); "|";                                                                           '07-Num.Item
            Print #1, TblCons1200("Indicador"); "|";                                                                                                  '08-Indicador  0-Entrada 1-Saida
            Print #1, Format(TblCons1200("Data"), "DDMMYYYY"); "|";                                                                                   '09-Data
            Print #1, TblCons1200("Cfop"); "|";                                                                                                       '10-Cfop
            Print #1, TblCons1200("Produto"); "|";                                                                                                    '11-Codigo do Item
            Print #1, Trim(PFormat(TblCons1200("Quantidade"), "99999999#,###")); "|";                                                                 '12-Quantidade do Item
            Print #1, Trim(PFormat(TblCons1200("Icms"), "99999999#,##")); "|";                                                                        '13-Icms Total
            Print #1, Trim(PFormat(TblCons1200("Confronto"), "99999999#,##")); "|";                                                                   '14-Valor Confronto
            Print #1, Trim(MNull(TblCons1200("Enquadramento")))                                                                                       '15-Enquadramento Item   0-Operação não ensejadora de Ressarcimento de ICMS-ST
            '********************************************************************************************************************
            TblCons1200.MoveNext
        Wend
    End If
    Set TblCons1200 = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub



