VERSION 5.00
Begin VB.Form FrmLivValidadorFiscal 
   Caption         =   "Validador Fiscal"
   ClientHeight    =   6585
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11295
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6585
   ScaleWidth      =   11295
   Begin VB.CommandButton cmdValidar 
      Caption         =   "Iniciar Validação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Iniciar validação da base de dados fiscal."
      Top             =   5400
      Width           =   1815
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "Validação de Dados "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   2880
      Width           =   11055
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Caption         =   "Validação de Estrutura "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   11055
   End
   Begin VB.Label LblDados 
      BackColor       =   &H80000014&
      BorderStyle     =   1  'Fixed Single
      Height          =   1935
      Left            =   120
      TabIndex        =   2
      Top             =   3240
      Width           =   11055
   End
   Begin VB.Label LblEstrutura 
      BackColor       =   &H80000014&
      BorderStyle     =   1  'Fixed Single
      Height          =   1935
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   11055
   End
End
Attribute VB_Name = "FrmLivValidadorFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdValidar_Click()
    
    '*********************************************************************************************************************************
    Me.Caption = "Notas com fornecedor não cadastrados."
    SQL = "SELECT DocumentoEmitente FROM EstGems WHERE DocumentoEmitente NOT IN (SELECT Codigo FROM CadFornecedor)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Set TblCon = Nothing
    '*********************************************************************************************************************************
    
    Me.Caption = "Analisa CST da Aba Fiscais - Impacto : Sped Fiscal."
    SQL = "SELECT Registro FROM EstGemsFiscais WHERE LENGTH(CST) < 3"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Set TblCon = Nothing
    
    
    Me.Caption = "Analisa Tipo '0' nas Ecfs Item - Impacto : Apuração de ICMS, Sintegra , Sped Fiscal."
    SQL = "SELECT C.ChaveRegistro" + Chr(13)
    SQL = SQL + ",C.LOJA" + Chr(13)
    SQL = SQL + ",C.DATA" + Chr(13)
    SQL = SQL + ",C.ECF" + Chr(13)
    SQL = SQL + ",P.CODIGO" + Chr(13)
    SQL = SQL + ",P.QUANTIDADE" + Chr(13)
    SQL = SQL + ",P.UNITARIO" + Chr(13)
    SQL = SQL + ",P.ICMS" + Chr(13)
    SQL = SQL + ",P.TIPO" + Chr(13)
    SQL = SQL + " FROM VI_SL_VENDASECF_PRODUTOS" + Link + "  P, VI_SL_VENDASECF" + Link + "  C" + Chr(13)
    SQL = SQL + " WHERE P.ChaveRegistro = C.ChaveRegistro" + Chr(13)
    SQL = SQL + " AND   P.ICMS='0'" + Chr(13)
    SQL = SQL + " AND   P.TIPO='0'" + Chr(13)
    SQL = SQL + " AND   C.DATA BETWEEN TO_DATE ('01/01/2011','DD/MM/RRRR') AND TO_DATE ('31/01/2011','DD/MM/RRRR')" + Chr(13)
    SQL = SQL + " ORDER BY C.LOJA,C.DATA,C.ECF,C.ChaveRegistro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Set TblCon = Nothing
    
    
    'Me.Caption = "."
    'SQL = ""
    'Set TblCons = AbreTabela.SqlSELECT(SQL)
    'Set TblCon = Nothing
    'Valida_Estrutura - Não entrar nessa parte por enquanto.
    'Valida_Dados - Não entrar nessa parte por enquanto.
End Sub
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Validador Fiscal"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Validador Fiscal"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()

End Sub
Private Sub Desativa_Botao()

End Sub
Private Sub Ativa_Campos()

End Sub
Private Sub Desativa_Campos()

End Sub
Private Sub Valida_Estrutura()
'*** Registro E0 *************************************************
'*** Registro G0 *************************************************
'*** Registro H0 *************************************************
'*** Registro R0 *************************************************
'*** Registro R0000 **********************************************
'*** Registro R0001 **********************************************
'*** Registro R0005 **********************************************
'*** Registro R0100 **********************************************
'*** Registro R0150 **********************************************
'*** Registro R0175 **********************************************
'*** Registro R0190 **********************************************
'*** Registro R0200 **********************************************
'*** Registro R0205 **********************************************
'*** Registro R0300 **********************************************
'*** Registro R0305 **********************************************
'*** Registro R0400 **********************************************
'*** Registro R0450 **********************************************
'*** Registro R0460 **********************************************
'*** Registro R0470 **********************************************
'*** Registro R0500 **********************************************
'*** Registro R0600 **********************************************
'*** Registro R0990 **********************************************
'*** Registro RC *************************************************
'*** Registro RC001 **********************************************
'*** Registro RC100 **********************************************
'*** Registro RC110 **********************************************
'*** Registro RC112 **********************************************
'*** Registro RC114 **********************************************
'*** Registro RC120 **********************************************
'*** Registro RC140 **********************************************
'*** Registro RC141 **********************************************
'*** Registro RC170 **********************************************
'*** Registro RC190 **********************************************
'*** Registro RC400 **********************************************
'*** Registro RC405 **********************************************
'*** Registro RC410 **********************************************
'*** Registro RC420 **********************************************
'*** Registro RC425 **********************************************
'*** Registro RC460 **********************************************
'*** Registro RC470 **********************************************
'*** Registro RC490 **********************************************
'*** Registro RC500 **********************************************
'*** Registro RC590 **********************************************
'*** Registro RC990 **********************************************
'*** Registro RD *************************************************
'*** Registro RD001 **********************************************
'*** Registro RD100 **********************************************
'*** Registro RD190 **********************************************
'*** Registro RD500 **********************************************
'*** Registro RD590 **********************************************
'*** Registro RD990 **********************************************
'*** Registro RE001 **********************************************
'*** Registro RE100 **********************************************
'*** Registro RE101 **********************************************
'*** Registro RE110 **********************************************
'*** Registro RE111 **********************************************
'*** Registro RE116 **********************************************
'*** Registro RE990 **********************************************
'*** Registro RG001 **********************************************
'*** Registro RG110 **********************************************
'*** Registro RG125 **********************************************
'*** Registro RG126 **********************************************
'*** Registro RG130 **********************************************
'*** Registro RG140 **********************************************
'*** Registro RG990 **********************************************
'*** Registro RH001 **********************************************
'*** Registro RH005 **********************************************
'*** Registro RH010 **********************************************
'*** Registro RH990 **********************************************
'*** Registro T1 *************************************************
'*** Registro T9 *************************************************
'*** Registro R1001 **********************************************
'*** Registro R1600 **********************************************
'*** Registro R1990 **********************************************
'*** Registro R9001 **********************************************
'*** Registro R9900 **********************************************
'*** Registro R9990 **********************************************
'*** Registro R9999 **********************************************
'*** Registro Numerico *******************************************
End Sub
Private Sub Valida_Dados()
'*** Registro E0 *************************************************
'*** Registro G0 *************************************************
'*** Registro H0 *************************************************
'*** Registro R0 *************************************************
'*** Registro R0000 **********************************************
'*** Registro R0001 **********************************************
'*** Registro R0005 **********************************************
'*** Registro R0100 **********************************************
'*** Registro R0150 **********************************************
'*** Registro R0175 **********************************************
'*** Registro R0190 **********************************************
'*** Registro R0200 **********************************************
'*** Registro R0205 **********************************************
'*** Registro R0300 **********************************************
'*** Registro R0305 **********************************************
'*** Registro R0400 **********************************************
'*** Registro R0450 **********************************************
'*** Registro R0460 **********************************************
'*** Registro R0470 **********************************************
'*** Registro R0500 **********************************************
'*** Registro R0600 **********************************************
'*** Registro R0990 **********************************************
'*** Registro RC *************************************************
'*** Registro RC001 **********************************************
'*** Registro RC100 **********************************************
    Me.Caption = "Validador Fiscal - Processando : REGISTRO C100 "
    LblDados.Caption = "REGISTRO C100-Gems": DoEvents
    
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " G.Registro," + Chr(13)
    SQL = SQL + " G.DocumentoEmitente," + Chr(13)
    SQL = SQL + " G.DocumentoEspecie," + Chr(13)
    SQL = SQL + " G.DocumentoSerie," + Chr(13)
    SQL = SQL + " G.Documento," + Chr(13)
    SQL = SQL + " G.ChaveNFe," + Chr(13)
    SQL = SQL + " G.IndPgto," + Chr(13)
    SQL = SQL + " G.DocumentoData," + Chr(13)
    SQL = SQL + " G.Data," + Chr(13)
    SQL = SQL + " G.Documento," + Chr(13)
    SQL = SQL + " G.ValorContabil," + Chr(13)
    SQL = SQL + " G.Cfop," + Chr(13)
    SQL = SQL + " NVL(G.Desconto,0) AS Desconto," + Chr(13)
    SQL = SQL + " NVL(G.DescontoItem,0) AS DescontoItem," + Chr(13)
    SQL = SQL + " G.ValorTotal," + Chr(13)
    SQL = SQL + " G.SegFrete," + Chr(13)
    SQL = SQL + " G.DespAces," + Chr(13)
    SQL = SQL + " G.BaseIcms," + Chr(13)
    SQL = SQL + " G.Icms," + Chr(13)
    SQL = SQL + " G.IcmsSt," + Chr(13)
    SQL = SQL + " G.SegFrete," + Chr(13)
    SQL = SQL + " G.Ipi" + Chr(13)
    SQL = SQL + " FROM EstGems G, CadTipoMovimento T" + Chr(13)
    SQL = SQL + " WHERE G.Data BETWEEN " + MsqlDat(TxtDataInicio) + " AND " + MsqlDat(TxtDataTermino) + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.TipoGems IN ('1','2') AND G.Cfop <> '9999'" + Chr(13)
    SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEspecie <> 'CT'" + Chr(13)
    SQL = SQL + " AND   T.EnergiaEletrica IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Transporte IS NULL " + Chr(13)
    SQL = SQL + " AND   T.Telecomunicacao IS NULL " + Chr(13)
    SQL = SQL + " AND   T.LivrosIcMs = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND   T.Codigo = G.Tipomovimento" + Chr(13)
    SQL = SQL + " ORDER BY G.Documentodata,G.Registro"
    Set TblConsRC100 = AbreTabela.SqlSELECT(SQL)
'*** Registro RC110 **********************************************
'*** Registro RC112 **********************************************
'*** Registro RC114 **********************************************
'*** Registro RC120 **********************************************
'*** Registro RC140 **********************************************
'*** Registro RC141 **********************************************
'*** Registro RC170 **********************************************
'*** Registro RC190 **********************************************
'*** Registro RC400 **********************************************
'*** Registro RC405 **********************************************
'*** Registro RC410 **********************************************
'*** Registro RC420 **********************************************
'*** Registro RC425 **********************************************
'*** Registro RC460 **********************************************
'*** Registro RC470 **********************************************
'*** Registro RC490 **********************************************
'*** Registro RC500 **********************************************
'*** Registro RC590 **********************************************
'*** Registro RC990 **********************************************
'*** Registro RD *************************************************
'*** Registro RD001 **********************************************
'*** Registro RD100 **********************************************
'*** Registro RD190 **********************************************
'*** Registro RD500 **********************************************
'*** Registro RD590 **********************************************
'*** Registro RD990 **********************************************
'*** Registro RE001 **********************************************
'*** Registro RE100 **********************************************
'*** Registro RE101 **********************************************
'*** Registro RE110 **********************************************
'*** Registro RE111 **********************************************
'*** Registro RE116 **********************************************
'*** Registro RE990 **********************************************
'*** Registro RG001 **********************************************
'*** Registro RG110 **********************************************
'*** Registro RG125 **********************************************
'*** Registro RG126 **********************************************
'*** Registro RG130 **********************************************
'*** Registro RG140 **********************************************
'*** Registro RG990 **********************************************
'*** Registro RH001 **********************************************
'*** Registro RH005 **********************************************
'*** Registro RH010 **********************************************
'*** Registro RH990 **********************************************
'*** Registro T1 *************************************************
'*** Registro T9 *************************************************
'*** Registro R1001 **********************************************
'*** Registro R1600 **********************************************
'*** Registro R1990 **********************************************
'*** Registro R9001 **********************************************
'*** Registro R9900 **********************************************
'*** Registro R9990 **********************************************
'*** Registro R9999 **********************************************
'*** Registro Numerico *******************************************
End Sub
