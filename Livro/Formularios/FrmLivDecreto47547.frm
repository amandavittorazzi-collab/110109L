VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivDecreto47547 
   Caption         =   "Decreto 47.547, de 06-12-2018"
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
   Icon            =   "FrmLivDecreto47547.frx":0000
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
      Begin VB.OptionButton OptTipo 
         Caption         =   "ESTOQUE"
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
         Height          =   210
         Index           =   1
         Left            =   5910
         TabIndex        =   11
         Top             =   1500
         Width           =   2000
      End
      Begin VB.OptionButton OptTipo 
         Caption         =   "MOVIMENTAÇÃO "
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
         Height          =   210
         Index           =   0
         Left            =   3840
         TabIndex        =   10
         Top             =   1500
         Value           =   -1  'True
         Width           =   2000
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
         Picture         =   "FrmLivDecreto47547.frx":08CA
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
         TabIndex        =   9
         ToolTipText     =   "Sair"
         Top             =   5200
         Width           =   3300
         _Version        =   65536
         _ExtentX        =   5821
         _ExtentY        =   1587
         _StockProps     =   78
         Caption         =   "&Sair"
         Outline         =   0   'False
         Picture         =   "FrmLivDecreto47547.frx":08E6
      End
      Begin Threed.SSCommand CmdOk 
         Height          =   900
         Left            =   4000
         TabIndex        =   8
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5200
         Width           =   3300
         _Version        =   65536
         _ExtentX        =   5821
         _ExtentY        =   1587
         _StockProps     =   78
         Caption         =   "&Gerar"
         Outline         =   0   'False
         Picture         =   "FrmLivDecreto47547.frx":0C00
      End
      Begin Threed.SSCommand CmdRel 
         Height          =   900
         Left            =   500
         TabIndex        =   7
         ToolTipText     =   "Relatório Demonstrativo"
         Top             =   5200
         Width           =   3300
         _Version        =   65536
         _ExtentX        =   5821
         _ExtentY        =   1587
         _StockProps     =   78
         Caption         =   "&Demonstrativo"
         Outline         =   0   'False
         Picture         =   "FrmLivDecreto47547.frx":0F1A
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10860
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
         TabIndex        =   6
         Top             =   4500
         Visible         =   0   'False
         Width           =   10500
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   1575
         Left            =   800
         Picture         =   "FrmLivDecreto47547.frx":1234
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
         Visible         =   0   'False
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
         Left            =   2790
         TabIndex        =   1
         Top             =   300
         Width           =   6000
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1575
         Left            =   9000
         Picture         =   "FrmLivDecreto47547.frx":FF73
         Stretch         =   -1  'True
         Top             =   300
         Width           =   1635
      End
   End
End
Attribute VB_Name = "FrmLivDecreto47547"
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
    If Not (ArquivExiste(CaminhoRelatorio + "Decreto47547." + LCase("Txt"))) Then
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
        Open CaminhoRelatorio + "Decreto47547." + LCase("Txt") For Output As #1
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
    Open CaminhoRelatorio + "Decreto47547." + LCase("Txt") For Output As #1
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
    Open CaminhoRelatorio + "Decreto47547." + LCase("Txt") For Input As #1
    Line Input #1, WW
    TxtCaminho = WW
    LblMens = "GERANDO : " + TxtCaminho + "Decreto47547_" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYYYY") + "." + LCase("Txt")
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
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_Decreto47547Tmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_Decreto47547Tmp AS" + Chr(13)
    If OptTipo(0).Value = True Then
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
    Else
        SQL = SQL + " SELECT 'I' AS Tipo,L.Registro,L.Data,TO_CHAR(L.Data,'DDMMRRRR') AS Documento,' ' AS DocumentoSerie,F.Codigo AS Participante,F.Nome,F.CnpjCpf,I.Produto" + Chr(13)
        SQL = SQL + " FROM   LivEstInv L,LivEstInvItem I,CadFornecedor F,CadEmpresa E" + Chr(13)
        SQL = SQL + " WHERE  L.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND    L.Empresa = E.Codigo" + Chr(13)
        SQL = SQL + " AND    E.Cnpj = F.CnpjCpf" + Chr(13)
        SQL = SQL + " AND    F.Codigo IN (SELECT Min (Ft.Codigo) FROM   CadFornecedor Ft WHERE E.Cnpj = Ft.CnpjCpf)" + Chr(13)
        SQL = SQL + " AND    L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND    L.Data  = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND    L.InvMesTP  = " + MSqlStr("8") + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto47547TmpPar ON " + "T" + UsuarioCodigo + "_Decreto47547Tmp(Participante)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto47547TmpReg ON " + "T" + UsuarioCodigo + "_Decreto47547Tmp(Registro)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto47547TmpPrd ON " + "T" + UsuarioCodigo + "_Decreto47547Tmp(Produto)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto47547TmpTip ON " + "T" + UsuarioCodigo + "_Decreto47547Tmp(Tipo)COMPUTE STATISTICS NOLOGGING"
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
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Decreto47547Rel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Decreto47547Rel AS" + Chr(13)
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
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_Decreto47547Tmp T," + Chr(13)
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
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Decreto47547Rel ADD (Qt_Prod_St_Comp  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Decreto47547Rel ADD (Vr_Icms_St_Comp  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Decreto47547Rel ADD (Vr_Fem_St_Comp  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Decreto47547Rel ADD (Qt_Prod_St_Rest NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Decreto47547Rel ADD (Vr_Icms_St_Rest  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_Decreto47547Rel ADD (Vr_Fem_St_Rest  NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Decreto47547ResTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Decreto47547ResTmp AS" + Chr(13)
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
    SQL = SQL + "                                       FROM " + "T" + UsuarioCodigo + "_Decreto47547Tmp" + Chr(13)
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
    SQL = SQL + "                                      FROM " + "T" + UsuarioCodigo + "_Decreto47547Tmp" + Chr(13)
    SQL = SQL + "                                      WHERE Tipo = 'P'" + Chr(13)
    SQL = SQL + "                                     ) " + Chr(13)
    SQL = SQL + "        AND   V.ChaveNfe IS NOT NULL" + Chr(13)
    SQL = SQL + "        UNION" + Chr(13)
    SQL = SQL + "        SELECT" + Chr(13)
    SQL = SQL + "             'I' AS Tipo," + Chr(13)
    SQL = SQL + "              L.Registro," + Chr(13)
    SQL = SQL + "              I.Produto," + Chr(13)
    SQL = SQL + "              I.Quantidade AS Qt_Prod_St_Comp," + Chr(13)
    SQL = SQL + "              NVL(I.ValorIcmsSt,0) + NVL(I.ValorIcms_St,0) AS Vr_Icms_St_Comp," + Chr(13)
    SQL = SQL + "              0 AS Vr_Fem_St_Comp," + Chr(13)
    SQL = SQL + "              0 AS Qt_Prod_St_Rest," + Chr(13)
    SQL = SQL + "              0 AS Vr_Icms_St_Rest," + Chr(13)
    SQL = SQL + "              0 AS Vr_Fem_St_Rest" + Chr(13)
    SQL = SQL + "        FROM LivEstInv L," + Chr(13)
    SQL = SQL + "             LivEstInvItem I," + Chr(13)
    SQL = SQL + "             CadProduto P" + Chr(13)
    SQL = SQL + "        WHERE L.Registro = I.Registro" + Chr(13)
    SQL = SQL + "        AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "        AND(L.Registro,I.Produto) IN (SELECT Registro,Produto" + Chr(13)
    SQL = SQL + "                                      FROM " + "T" + UsuarioCodigo + "_Decreto47547Tmp" + Chr(13)
    SQL = SQL + "                                      WHERE Tipo = 'I'" + Chr(13)
    SQL = SQL + "                                     ) " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto47547ResTmpReg ON " + "T" + UsuarioCodigo + "_Decreto47547ResTmp(Registro)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto47547ResTmpPrd ON " + "T" + UsuarioCodigo + "_Decreto47547ResTmp(Produto)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto47547ResTmpTip ON " + "T" + UsuarioCodigo + "_Decreto47547ResTmp(Tipo)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_Decreto47547Rel A SET" + Chr(13)
        SQL = SQL + "(" + Chr(13)
        SQL = SQL + "   A.Qt_Prod_St_Comp," + Chr(13)
        SQL = SQL + "   A.Vr_Icms_St_Comp," + Chr(13)
        SQL = SQL + "   A.Vr_Fem_St_Comp," + Chr(13)
        SQL = SQL + "   A.Qt_Prod_St_REst," + Chr(13)
        SQL = SQL + "   A.Vr_Icms_St_REst," + Chr(13)
        SQL = SQL + "   A.Vr_Fem_St_REst" + Chr(13)
        SQL = SQL + ")=(SELECT" + Chr(13)
        SQL = SQL + "              SUM(B.Qt_Prod_St_Comp)," + Chr(13)
        SQL = SQL + "              SUM(B.Vr_Icms_St_Comp)," + Chr(13)
        SQL = SQL + "              SUM(B.Vr_Fem_St_Comp)," + Chr(13)
        SQL = SQL + "              SUM(B.Qt_Prod_St_REst)," + Chr(13)
        SQL = SQL + "              SUM(B.Vr_Icms_St_REst)," + Chr(13)
        SQL = SQL + "              SUM(B.Vr_Fem_St_REst)" + Chr(13)
        SQL = SQL + "       FROM   " + "T" + UsuarioCodigo + "_Decreto47547ResTmp B" + Chr(13)
        SQL = SQL + "       WHERE  A.Tipo=B.Tipo" + Chr(13)
        SQL = SQL + "       AND    A.Registro=B.Registro" + Chr(13)
        SQL = SQL + "       AND    A.CodigoProduto=B.Produto" + Chr(13)
        SQL = SQL + "    )" + Chr(13)
        SQL = SQL + " WHERE  EXISTS(SELECT 1 FROM   " + "T" + UsuarioCodigo + "_Decreto47547ResTmp B" + Chr(13)
        SQL = SQL + "               WHERE  A.Tipo=B.Tipo" + Chr(13)
        SQL = SQL + "               AND    A.Registro=B.Registro" + Chr(13)
        SQL = SQL + "               AND    A.CodigoProduto=B.Produto" + Chr(13)
        SQL = SQL + "             )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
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
        SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_Decreto47547ResTmp" + Chr(13)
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
                SQL = " UPDATE " + "T" + UsuarioCodigo + "_Decreto47547ResTmp SET" + Chr(13)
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
    
    '****************************************************************************************************************************
    LblNavegacao.Caption = "": DoEvents
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    LblNavegacao.Visible = False
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "Decreto47547.rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório do Decreto4754"
    Imprimir.Action = 1
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub CmdOk_Click()
    '****************************************************************************************************************************
    Dim Numeral                                                                As Integer
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMens.Visible = True
    LblNavegacao.Visible = True
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_Decreto47547Tmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_Decreto47547Tmp AS" + Chr(13)
    If OptTipo(0).Value = True Then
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
    Else
        SQL = SQL + " SELECT 'I' AS Tipo,L.Registro,F.Codigo AS Participante,I.Produto" + Chr(13)
        SQL = SQL + " FROM   LivEstInv L,LivEstInvItem I,CadFornecedor F,CadEmpresa E" + Chr(13)
        SQL = SQL + " WHERE  L.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND    L.Empresa = E.Codigo" + Chr(13)
        SQL = SQL + " AND    E.Cnpj = F.CnpjCpf" + Chr(13)
        SQL = SQL + " AND    F.Codigo IN (SELECT Min (Ft.Codigo) FROM   CadFornecedor Ft WHERE E.Cnpj = Ft.CnpjCpf)" + Chr(13)
        SQL = SQL + " AND    L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND    L.Data  = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND    L.InvMesTP  = " + MSqlStr("8") + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto47547TmpPar ON " + "T" + UsuarioCodigo + "_Decreto47547Tmp(Participante)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto47547TmpReg ON " + "T" + UsuarioCodigo + "_Decreto47547Tmp(Registro)COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************,
    Registro_Unico
    '****************************************************************************************************************************
    LblNavegacao.Caption = "": DoEvents
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    LblMens.Visible = False
    LblNavegacao.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
    '****************************************************************************************************************************
End Sub
Private Sub Registro_Unico()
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
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ProdutosMgTmp"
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
    SQL = SQL + "           " + "T" + UsuarioCodigo + "_Decreto47547Tmp T," + Chr(13)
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
            Print #1, TblConsPro("Produto"); "|";                                                                                                     '01-Codigo do Item
            Print #1, TblConsPro("Ncm"); "|";                                                                                                         '02-Ncm
            Print #1, TblConsPro("Ean"); "|";                                                                                                         '03-Ean
            Print #1, MTrimDos(TblConsPro("Nome")); "|";                                                                                              '04-Descr do Item
            Print #1, MTrimDos(TblConsPro("Unidade")); "|";                                                                                           '05-Unidade
            '****************************************************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + "       SUM(Qt_Prod_St_Comp) AS Qt_Prod_St_Comp," + Chr(13)
            SQL = SQL + "       SUM(Vr_Icms_St_Comp) AS Vr_Icms_St_Comp," + Chr(13)
            SQL = SQL + "       SUM(Vr_Fem_St_Comp) AS Vr_Fem_St_Comp," + Chr(13)
            SQL = SQL + "       SUM(Qt_Prod_St_Rest) AS Qt_Prod_St_Rest," + Chr(13)
            SQL = SQL + "       SUM(Vr_Icms_St_Rest) AS Vr_Icms_St_Rest," + Chr(13)
            SQL = SQL + "       SUM(Vr_Fem_St_Rest) AS Vr_Fem_St_Rest" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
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
            SQL = SQL + "                                       FROM " + "T" + UsuarioCodigo + "_Decreto47547Tmp" + Chr(13)
            SQL = SQL + "                                       WHERE Tipo = 'G'" + Chr(13)
            SQL = SQL + "                                      )" + Chr(13)
            SQL = SQL + "        AND I.Produto = " + MSqlStr(TblConsPro("Codigo")) + Chr(13)
            SQL = SQL + "        AND   G.ChaveNfe IS NOT NULL" + Chr(13)
            SQL = SQL + "        UNION" + Chr(13)
            SQL = SQL + "        SELECT" + Chr(13)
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
            SQL = SQL + "                                      FROM " + "T" + UsuarioCodigo + "_Decreto47547Tmp" + Chr(13)
            SQL = SQL + "                                      WHERE Tipo = 'P'" + Chr(13)
            SQL = SQL + "                                     ) " + Chr(13)
            SQL = SQL + "        AND I.Produto = " + MSqlStr(TblConsPro("Codigo")) + Chr(13)
            SQL = SQL + "        AND   V.ChaveNfe IS NOT NULL" + Chr(13)
            SQL = SQL + "      )"
            Set TblConsSt = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************************************
            Print #1, Trim(PFormat(TblConsSt("Qt_Prod_St_Comp"), "99999999#,###")); "|";                                                              '06-Qt_Prod_St_Comp
            Print #1, Trim(PFormat(TblConsSt("Vr_Icms_St_Comp"), "99999999#,###")); "|";                                                              '07-Vr_Icms_St_Comp
            Print #1, Trim(PFormat(TblConsSt("Vr_Fem_St_Comp"), "99999999#,###")); "|";                                                               '08-Vr_Fem_St_Comp
            Print #1, Trim(PFormat(TblConsSt("Qt_Prod_St_Rest"), "99999999#,###")); "|";                                                              '09-Qt_Prod_St_Rest
            Print #1, Trim(PFormat(TblConsSt("Vr_Icms_St_Rest"), "99999999#,###")); "|";                                                              '10-Vr_Icms_St_Rest
            Print #1, Trim(PFormat(TblConsSt("Vr_Fem_St_Rest"), "99999999#,###")); "|"                                                                '11-Vr_Fem_St_Rest
            '********************************************************************************************************************
            Set TblConsSt = Nothing
            '****************************************************************************************************************************
            TblConsPro.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblConsPro = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub



