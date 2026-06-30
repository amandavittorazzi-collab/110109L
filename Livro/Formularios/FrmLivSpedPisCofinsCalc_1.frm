VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmLivSpedPisCofinsCalc_1 
   Caption         =   "Calculo da Apuração do Sped PisCofins"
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
   Icon            =   "FrmLivSpedPisCofinsCalc_1.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraPrincipal 
      Height          =   6315
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
      _ExtentY        =   11139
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
      Begin VB.Label LblCst 
         AutoSize        =   -1  'True
         Caption         =   "CST 5?"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   72
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1650
         Left            =   3195
         TabIndex        =   2
         Top             =   4395
         Visible         =   0   'False
         Width           =   4965
      End
      Begin VB.Image Image1 
         Height          =   1620
         Left            =   4590
         Picture         =   "FrmLivSpedPisCofinsCalc_1.frx":030A
         Stretch         =   -1  'True
         Top             =   2000
         Width           =   1890
      End
      Begin VB.Label LblMns 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2340
         TabIndex        =   1
         Top             =   1050
         Width           =   6855
      End
   End
   Begin VB.Label LblAguarde 
      Alignment       =   2  'Center
      BackColor       =   &H000000FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "AGUARDE !!!   ANALISANDO DADOS INCONSISTÊNTES"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   2055
      Left            =   2000
      TabIndex        =   3
      Top             =   2000
      Width           =   7605
   End
End
Attribute VB_Name = "FrmLivSpedPisCofinsCalc_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DataInicio As String
Dim DataTermino  As String
Dim EmpresaBase As String
Dim Registro As Variant
Dim TotVlCred  As Double
Dim TotVlCredDeb  As Double
Dim TotCredDescAnt As Double
Dim Indicador As String
Dim Presumido As Boolean
Dim Apurar1100_1500_Pis As Double
Dim Apurar1100_1500_Cofins As Double
Dim Apurar1100_1500_BasePis As Double
Dim Apurar1100_1500_BaseCofins As Double
Dim Apurado1100_1500 As Boolean
'********************************************************************************************************************************
Dim CstEntrada            As String
'********************************************************************************************************************************
Dim CalculoExato          As Boolean
'********************************************************************************************************************************
Dim ExisteCredito         As Boolean
'********************************************************************************************************************************
Dim Tributado             As Double
Dim NaoTributado          As Double
Dim Exportacao            As Double
Dim Cumulativo            As Double
Dim Total                 As Double
'********************************************************************************************************************************
Dim Fator101              As Double
Dim Fator201              As Double
Dim Fator301              As Double
Dim FatorCum              As Double
'********************************************************************************************************************************
Dim VlrDebitoPis          As Double
Dim VlrDebitoPis101       As Double
Dim VlrDebitoPis201       As Double
Dim VlrCreditoPis         As Double
Dim VlrCreditoPis101      As Double
Dim VlrCreditoPis201      As Double
Dim VlrDebitoCofins       As Double
Dim VlrDebitoCofins101    As Double
Dim VlrDebitoCofins201    As Double
Dim VlrCreditoCofins      As Double
Dim VlrCreditoCofins101   As Double
Dim VlrCreditoCofins201   As Double
'********************************************************************************************************************************
Dim SaldoPis              As Double
Dim SaldoPis101           As Double
Dim SaldoPis201           As Double
Dim SaldoCofins           As Double
Dim SaldoCofins101        As Double
Dim SaldoCofins201        As Double
'********************************************************************************************************************************
Dim EmpConsolidado        As String
'********************************************************************************************************************************
Dim ProcDescIcms          As Boolean
'********************************************************************************************************************************
Private Sub Form_Load()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    LblCst.Visible = False
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    FraPrincipal.Visible = True
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim Cst50 As Boolean
    Dim Cst53 As Boolean
    '****************************************************************************************************************************
    CalculoExato = False
    '****************************************************************************************************************************
    Cst50 = False
    Cst53 = False
    '****************************************************************************************************************************
    EmpConsolidado = Mid(Transfer, 1, 2)
    DataInicio = Mid(Transfer, 4, 10)
    DataTermino = Mid(Transfer, 15, 10)
    EmpresaBase = Mid(Transfer, 25)
    EmpresaBase = Trim(Replace(Replace(EmpresaBase, "AND", ""), "Empresa", ""))
    '****************************************************************************************************************************
    If DataInicio <> MDataPri(DataInicio) Then DataInicio = MDataPri(DataInicio)
    If DataTermino <> MDataUlt(DataTermino) Then DataTermino = MDataUlt(DataTermino)
    '****************************************************************************************************************************
    SQL = " SELECT CstPis FROM " + TabLivSpedPisCofinsApur + Chr(13)
    SQL = SQL + " WHERE CstPis BETWEEN '50' AND '53'" + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " GROUP BY CstPis"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If TblCons("CstPis") = "50" Then Cst50 = True
            If TblCons("CstPis") = "53" Then Cst53 = True
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If Cst50 = True And Cst53 = True Then
        On Error Resume Next
        MsgBox "Existem Cst 50 e 53 !!!" + Chr(13) + Chr(13) + "  Favor Analisar ..." + Chr(13) + Chr(13) + "NÃO CALCULADO", vbCritical, "Atenção"
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    CstEntrada = "53"
    LblCst = "CST 53"
    '****************************************************************************************************************************
    If Cst50 = True And Cst53 = False Then
        CstEntrada = "50"
        LblCst = "CST 50"
        DoEvents
    End If
    '****************************************************************************************************************************
    LblCst.Visible = True
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM   LivSpedPisCofinsC111" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Inicio<=" + MSqlDat(DataInicio) + Chr(13)
    SQL = SQL + " AND   Termino>=" + MSqlDat(DataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
       ProcDescIcms = True
    Else
       ProcDescIcms = False
    End If
    Set TblCons = Nothing
    '***************************************************************************************************************************
    Registro_0111
    '****************************************************************************************************************************
    Registro_1100_1500
    '****************************************************************************************************************************
    Registro_M100
    '****************************************************************************************************************************
    Registro_M200
    '****************************************************************************************************************************
    Registro_M400
    '****************************************************************************************************************************
    TotVlCred = 0
    TotVlCredDeb = 0
    '****************************************************************************************************************************
    Registro_M500
    '****************************************************************************************************************************
    Registro_M600
    '****************************************************************************************************************************
    Registro_M800
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub Registro_0111()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0111 ****************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT SUM(NVL(BasePis,0)) AS Total FROM VendaPedido" + Chr(13)
    SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   Nota IS NOT NULL"
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumTribMi = MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(NVL(BasePisCofins,0)) AS Total FROM LivCte" + Chr(13)
    SQL = SQL + " WHERE Emissao BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND   Situacao <> '05'" + Chr(13)
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumTribMi = RecBruNcumTribMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(NVL(BasePis,0)) AS Total FROM VendaEcf" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumTribMi = RecBruNcumTribMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ValorContabil - NVL(BasePis,0)) AS Total FROM VendaPedido" + Chr(13)
    SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   Nota IS NOT NULL"
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumNtMi = MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Total - NVL(BasePisCofins,0)) AS Total FROM LivCte" + Chr(13)
    SQL = SQL + " WHERE Emissao BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND    Situacao <> '05'" + Chr(13)
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumNtMi = RecBruNcumNtMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ValorContabil - NVL(BasePis,0))  AS Total FROM VendaEcf" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumNtMi = RecBruNcumNtMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(VlrOper) AS Total FROM LivsPedPisCofinsF100" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND IndOper = '1'"
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumTribMi = RecBruNcumTribMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(VlrOper) AS Total FROM LivsPedPisCofinsF100" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND IndOper = '2'"
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumNtMi = RecBruNcumNtMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    RecBruNcumExp = 0
    RecBruCum = 0
    RecBruToTal = RecBruNcumTribMi + RecBruNcumNtMi
    '****************************************************************************************************************************
    SQL = "SELECT MAX(Registro) FROM LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado)
    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
    Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
    Set TblConsReg = Nothing
    Registro = EmpConsolidado + Mid(Registro, 3)
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofins0111 (" + Chr(13)
    SQL = SQL + " Registro , " + Chr(13)
    SQL = SQL + " Empresa , " + Chr(13)
    SQL = SQL + " Data , " + Chr(13)
    SQL = SQL + " RecBruNcumTribMi , " + Chr(13)
    SQL = SQL + " RecBruNcumNtMi , " + Chr(13)
    SQL = SQL + " RecBruNcumExp , " + Chr(13)
    SQL = SQL + " RecBruCum , " + Chr(13)
    SQL = SQL + " RecBruTotal ) " + Chr(13)
    SQL = SQL + " VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)
    SQL = SQL + MSqlDat(DataInicio) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruNcumTribMi) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruNcumNtMi) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruNcumExp) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruCum) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruToTal) + ")"
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Registro_1100_1500()
    '****************************************************************************************************************************
    Dim VlSaldo                                                                As Double
    Dim VlSaldoApr                                                             As Double
    Dim VlSaldo101                                                             As Double
    Dim VlSaldo201                                                             As Double
    Dim VlCredDesc                                                             As Double
    Dim VlCredDesc101                                                          As Double
    Dim VlCredDesc201                                                          As Double
    Dim VlAproveitado                                                          As Double
    Dim DataBaseCredito                                                        As Date
    Dim DataBaseCreditoCofins                                                  As Date
    Dim DataBaseCreditoPis                                                     As Date
    Dim VlSaldoAnterior                                                        As Double
    Dim VlSaldoCtrl                                                            As Double
    Dim VlSaldoCred                                                            As Double
    '****************************************************************************************************************************
    Dim CodCred                                                                As String
    Dim Registro                                                               As String
    Dim Registro101                                                            As String
    Dim Registro201                                                            As String
    '****************************************************************************************************************************
    Dim ValorIcmsCredito                                                       As Double
    Dim ValorIcmsCreditoPis                                                    As Double
    Dim ValorIcmsCreditoCofins                                                 As Double
    '****************************************************************************************************************************
    Me.Caption = "Processando : 1100/1500"
    LblMns.Caption = "1100/1500-Saldos de PisPasep/Cofins": DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT MAX(Data) AS Dts FROM LivSpedPisCofins1100  WHERE Empresa=" + MSqlStr(EmpConsolidado) + " AND Data < " + MSqlDat(DataTermino)
    Set TblConsDts = AbreTabela.SqlSELECT(SQL)
    Dts = TblConsDts("Dts")
    Set TblConsDts = Nothing
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlSaldo=SldCredFim" + Chr(13)
    SQL = SQL + " WHERE  Data=" + MSqlDat(Dts) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlSaldo=SldCredFim" + Chr(13)
    SQL = SQL + " WHERE  Data=" + MSqlDat(Dts) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo " + EmpresaBase + " ORDER BY Codigo"
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
        Presumido = False
    Else
        Presumido = True
    End If
    '*****************************************************************************************************************************
    ValorIcmsCredito = 0
    '*****************************************************************************************************************************
    If ProcDescIcms = False Then
        If TblConsLivEmpresa("R1050") = "01" _
            Or TblConsLivEmpresa("R1050") = "02" _
            Or TblConsLivEmpresa("R1050") = "21" _
            Or TblConsLivEmpresa("R1050") = "41" _
            Or TblConsLivEmpresa("R1050") = "42" Then
            SQL = " SELECT "
            SQL = SQL + " SUM (PisBase) AS PisBase," + Chr(13)
            SQL = SQL + " SUM (ValorIcms) AS ValorIcms" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT" + Chr(13)
            SQL = SQL + "       SUM(I.PisBase) AS PisBase," + Chr(13)
            SQL = SQL + "       SUM(I.ValorIcms) AS ValorIcms" + Chr(13)
            SQL = SQL + "       FROM   VendaPedido V," + Chr(13)
            SQL = SQL + "              VendaPedidoItem I" + Chr(13)
            SQL = SQL + "       WHERE  V.Registro=I.Registro" + Chr(13)
            SQL = SQL + "       " + PLstSel("A", FrmLivSpedPisCofins.ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
            SQL = SQL + "       AND    V.DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + "       AND    V.EntSai='S'" + Chr(13)
            SQL = SQL + "       AND    V.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
            SQL = SQL + "       AND    V.Cfop IN (SELECT Codigo FROM   LivCfop WHERE  Servico IS NULL)" + Chr(13)
            SQL = SQL + "       AND    SUBSTR(V.Cfop,2,3) NOT IN ('605','602')" + Chr(13)
            SQL = SQL + "       AND    V.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + "       AND    V.CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + "       AND    V.SituacaoDocFiscal NOT IN ('02','04')" + Chr(13)
            SQL = SQL + "       AND    I.ValorIcms<>0" + Chr(13)
            SQL = SQL + "       AND    I.Pis=0" + Chr(13)
            SQL = SQL + "       AND    I.CstPis<>'01'" + Chr(13)
            SQL = SQL + "       UNION All" + Chr(13)
            SQL = SQL + "       SELECT" + Chr(13)
            SQL = SQL + "       SUM(BasePisCofins) AS PisBase," + Chr(13)
            SQL = SQL + "       SUM(ValorIcms) AS ValorIcms" + Chr(13)
            SQL = SQL + "       FROM LivCte" + Chr(13)
            SQL = SQL + "       WHERE Emissao BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + "       " + PLstSel("A", FrmLivSpedPisCofins.ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
            SQL = SQL + "       AND    SUBSTR(Cfop,2,3) NOT IN ('605','602')" + Chr(13)
            SQL = SQL + "       AND    Situacao NOT IN ('02','04')" + Chr(13)
            SQL = SQL + "       AND    ValorIcms<>0" + Chr(13)
            SQL = SQL + "       AND    ValorPis=0" + Chr(13)
            SQL = SQL + "       AND    CstPisCofins<>'01'" + Chr(13)
            SQL = SQL + "       AND    Situacao <> '05'" + Chr(13)
            SQL = SQL + "       UNION All" + Chr(13)
            SQL = SQL + "       SELECT" + Chr(13)
            SQL = SQL + "       SUM(I.PisBase) AS PisBase," + Chr(13)
            SQL = SQL + "       SUM(I.ValorIcms) AS ValorIcms" + Chr(13)
            SQL = SQL + "       FROM   VendaEcf V," + Chr(13)
            SQL = SQL + "              VendaEcfCupom C," + Chr(13)
            SQL = SQL + "              VendaEcfCupomItem I" + Chr(13)
            SQL = SQL + "       WHERE  V.Registro=C.Registro" + Chr(13)
            SQL = SQL + "       AND    C.Cupom=I.Cupom" + Chr(13)
            SQL = SQL + "       AND    V.Registro=I.Registro" + Chr(13)
            SQL = SQL + "       " + PLstSel("A", FrmLivSpedPisCofins.ListaEmpresa, 2, "L", True, "V.Empresa") + Chr(13)
            SQL = SQL + "       AND    V.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + "       AND    V.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  IncidentePisCofins='X')" + Chr(13)
            SQL = SQL + "       AND    C.Situacao='00'" + Chr(13)
            SQL = SQL + "       AND    I.ValorIcms<>0" + Chr(13)
            SQL = SQL + "       AND    I.Pis=0" + Chr(13)
            SQL = SQL + "       AND    I.CstPis<>'01'" + Chr(13)
            SQL = SQL + "      )" + Chr(13)
            Set TblConsM215VlrIcmsDed = AbreTabela.SqlSELECT(SQL)
            ValorIcmsCredito = MVal(TblConsM215VlrIcmsDed("ValorIcms"))
            Set TblConsM215VlrIcmsDed = Nothing
        End If
    End If
    '*****************************************************************************************************************************
    ValorIcmsCreditoPis = Int(ValorIcmsCredito * 1.65) / 100
    ValorIcmsCreditoCofins = Int(ValorIcmsCredito * 7.6) / 100
    '*****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT  SUM(RecBruNcumTribMi) AS Tributado,SUM(RecBruNcumNtMi) AS NaoTributado,SUM(RecBruNcumExp) AS Exportacao,SUM(RecBruCum) AS Cumulativo,SUM(RecBruTotal) AS Total" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
    Tributado = MVal(TblConsM500("Tributado"))
    NaoTributado = MVal(TblConsM500("NaoTributado"))
    Exportacao = MVal(TblConsM500("Exportacao"))
    Cumulativo = MVal(TblConsM500("Cumulativo"))
    Total = MVal(TblConsM500("Total"))
    Set TblConsM500 = Nothing
    '*****************************************************************************************************************************
    If CstEntrada = "50" Then
        Tributado = Tributado + NaoTributado
        NaoTributado = 0
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    SQL = " SELECT  ROUND(SUM(BasePis*AliqPis/100),2) AS VlrDebitoPis,ROUND(SUM(BaseCofins*AliqCofins/100),2) AS VlrDebitoCofins" + Chr(13)
    SQL = SQL + " FROM   " + TabLivSpedPisCofinsApur + Chr(13)
    SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    CstPis BETWEEN " + MSqlStr("01") + " AND    " + MSqlStr("03") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
   'Darlan 14/12/2020
   'VlrDebitoPis = MVal(TblCons("VlrDebitoPis"))
   'VlrDebitoCofins = MVal(TblCons("VlrDebitoCofins"))
    VlrDebitoPis = MVal(TblCons("VlrDebitoPis")) - ValorIcmsCreditoPis
    VlrDebitoCofins = MVal(TblCons("VlrDebitoCofins")) - ValorIcmsCreditoCofins
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT  ROUND(SUM(BasePis*AliqPis/100),2) AS VlrCreditoPis,ROUND(SUM(BaseCofins*AliqCofins/100),2) AS VlrCreditoCofins" + Chr(13)
    SQL = SQL + " FROM   " + TabLivSpedPisCofinsApur + Chr(13)
    SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    CstPis BETWEEN " + MSqlStr("50") + " AND    " + MSqlStr("66") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    'Darlan 14/12/2020
    'VlrCreditoPis = MVal(TblCons("VlrCreditoPis")) + ValorIcmsCreditoPis
    'VlrCreditoCofins = MVal(TblCons("VlrCreditoCofins")) + ValorIcmsCreditoCofins
    VlrCreditoPis = MVal(TblCons("VlrCreditoPis"))
    VlrCreditoCofins = MVal(TblCons("VlrCreditoCofins"))
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    If VlrDebitoPis - VlrCreditoPis < 0 Then
        Indicador = "1"
    Else
        Indicador = "0"
    End If
    '*****************************************************************************************************************************
    SaldoPis = Round(VlrDebitoPis - VlrCreditoPis, 2)
    SaldoCofins = Round(VlrDebitoCofins - VlrCreditoCofins, 2)
    '*****************************************************************************************************************************
    If CstEntrada = "50" Then
        SQL = "SELECT COUNT(*) FROM   LivSpedPisCofins1100 WHERE  CodCred='201'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Qtd201 = TblCons(0)
        Set TblCons = Nothing
        If Qtd201 <> 0 Then
            '*********************************************************************************************************************
            SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofins1100Tmp" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofins1100Tmp AS" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + "  MIN(Registro)           AS Registro," + Chr(13)
            SQL = SQL + "  Empresa                 AS Empresa," + Chr(13)
            SQL = SQL + "  Data                    AS Data," + Chr(13)
            SQL = SQL + "  OrigCred                AS OrigCred," + Chr(13)
            SQL = SQL + "  CnpjsUc                 AS CnpjsUc," + Chr(13)
            SQL = SQL + "  '101'                   AS CodCred," + Chr(13)
            SQL = SQL + "  SUM(VlCredApu)          AS VlCredApu," + Chr(13)
            SQL = SQL + "  SUM(VlCredExtapu)       AS VlCredExtapu," + Chr(13)
            SQL = SQL + "  SUM(VlTotCredApu)       AS VlTotCredApu," + Chr(13)
            SQL = SQL + "  SUM(VlCredDescPaant)    AS VlCredDescPaant," + Chr(13)
            SQL = SQL + "  SUM(VlCredPerpaant)     AS VlCredPerpaant," + Chr(13)
            SQL = SQL + "  SUM(VlCredDCOmppaant)   AS VlCredDCOmppaant," + Chr(13)
            SQL = SQL + "  SUM(SDCRedDispefd)      AS SDCRedDispefd," + Chr(13)
            SQL = SQL + "  SUM(VlCredDescEfd)      AS VlCredDescEfd," + Chr(13)
            SQL = SQL + "  SUM(VlCredPeRefD)       AS VlCredPeRefD," + Chr(13)
            SQL = SQL + "  SUM(VlCredDCOmpefd)     AS VlCredDCOmpefd," + Chr(13)
            SQL = SQL + "  SUM(VlCredTrans)        AS VlCredTrans," + Chr(13)
            SQL = SQL + "  SUM(VlCredOut)          AS VlCredOut," + Chr(13)
            SQL = SQL + "  SUM(SldCredFim)         AS SldCredFim," + Chr(13)
            SQL = SQL + "  DataBaseCredito         AS DataBaseCredito," + Chr(13)
            SQL = SQL + "  SUM(VlCraproveitado)    AS VlCraproveitado," + Chr(13)
            SQL = SQL + "  SUM(VlSaldo)            AS VlSaldo," + Chr(13)
            SQL = SQL + "  SUM(VlSaldoAnterior)    AS VlSaldoAnterior," + Chr(13)
            SQL = SQL + "  MIN(Referencia)         AS Referencia" + Chr(13)
            SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " GROUP BY   Empresa," + Chr(13)
            SQL = SQL + "            Data," + Chr(13)
            SQL = SQL + "            OrigCred," + Chr(13)
            SQL = SQL + "            CnpjsUc," + Chr(13)
            SQL = SQL + "            '101'," + Chr(13)
            SQL = SQL + "            DataBaseCredito" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = "DELETE LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND    Data>=" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = "INSERT INTO LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " SELECT * FROM   " + "T" + UsuarioCodigo + "_LivSpedPisCofins1100Tmp" + Chr(13)
            SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofins1500Tmp" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofins1500Tmp AS" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + "  MIN(Registro)           AS Registro," + Chr(13)
            SQL = SQL + "  Empresa                 AS Empresa," + Chr(13)
            SQL = SQL + "  Data                    AS Data," + Chr(13)
            SQL = SQL + "  OrigCred                AS OrigCred," + Chr(13)
            SQL = SQL + "  CnpjsUc                 AS CnpjsUc," + Chr(13)
            SQL = SQL + "  '101'                   AS CodCred," + Chr(13)
            SQL = SQL + "  SUM(VlCredApu)          AS VlCredApu," + Chr(13)
            SQL = SQL + "  SUM(VlCredExtapu)       AS VlCredExtapu," + Chr(13)
            SQL = SQL + "  SUM(VlTotCredApu)       AS VlTotCredApu," + Chr(13)
            SQL = SQL + "  SUM(VlCredDescPaant)    AS VlCredDescPaant," + Chr(13)
            SQL = SQL + "  SUM(VlCredPerpaant)     AS VlCredPerpaant," + Chr(13)
            SQL = SQL + "  SUM(VlCredDCOmppaant)   AS VlCredDCOmppaant," + Chr(13)
            SQL = SQL + "  SUM(SDCRedDispefd)      AS SDCRedDispefd," + Chr(13)
            SQL = SQL + "  SUM(VlCredDescEfd)      AS VlCredDescEfd," + Chr(13)
            SQL = SQL + "  SUM(VlCredPeRefD)       AS VlCredPeRefD," + Chr(13)
            SQL = SQL + "  SUM(VlCredDCOmpefd)     AS VlCredDCOmpefd," + Chr(13)
            SQL = SQL + "  SUM(VlCredTrans)        AS VlCredTrans," + Chr(13)
            SQL = SQL + "  SUM(VlCredOut)          AS VlCredOut," + Chr(13)
            SQL = SQL + "  SUM(SldCredFim)         AS SldCredFim," + Chr(13)
            SQL = SQL + "  DataBaseCredito         AS DataBaseCredito," + Chr(13)
            SQL = SQL + "  SUM(VlCraproveitado)    AS VlCraproveitado," + Chr(13)
            SQL = SQL + "  SUM(VlSaldo)            AS VlSaldo," + Chr(13)
            SQL = SQL + "  SUM(VlSaldoAnterior)    AS VlSaldoAnterior," + Chr(13)
            SQL = SQL + "  MIN(Referencia)         AS Referencia" + Chr(13)
            SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
            SQL = SQL + " GROUP BY   Empresa," + Chr(13)
            SQL = SQL + "            Data," + Chr(13)
            SQL = SQL + "            OrigCred," + Chr(13)
            SQL = SQL + "            CnpjsUc," + Chr(13)
            SQL = SQL + "            '101'," + Chr(13)
            SQL = SQL + "            DataBaseCredito" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = "DELETE LivSpedPisCofins1500" + Chr(13)
            SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND    Data>=" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = "INSERT INTO LivSpedPisCofins1500" + Chr(13)
            SQL = SQL + " SELECT * FROM   " + "T" + UsuarioCodigo + "_LivSpedPisCofins1500Tmp" + Chr(13)
            SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
        End If
    End If
    '*****************************************************************************************************************************
    If Total <> 0 Then
        Fator101 = Tributado / Total
        If CstEntrada = "53" Then
            Fator201 = 1 - Fator101
        Else
            Fator201 = 0
        End If
        Fator301 = 0
        FatorCum = Cumulativo / Total
    Else
        Fator101 = 1
        Fator201 = 0
        Fator301 = 0
        FatorCum = 0
    End If
    '*****************************************************************************************************************************
    VlrDebitoPis101 = Round(VlrDebitoPis * Fator101, 2)
    VlrDebitoPis201 = VlrDebitoPis - VlrDebitoPis101
    VlrCreditoPis101 = Round(VlrCreditoPis * Fator101, 2)
    VlrCreditoPis201 = VlrCreditoPis - VlrCreditoPis101
    '*****************************************************************************************************************************
    VlrDebitoCofins101 = Round(VlrDebitoCofins * Fator101, 2)
    VlrDebitoCofins201 = VlrDebitoCofins - VlrDebitoCofins101
    VlrCreditoCofins101 = Round(VlrCreditoCofins * Fator101, 2)
    VlrCreditoCofins201 = VlrCreditoCofins - VlrCreditoCofins101
    '*****************************************************************************************************************************
    SaldoPis101 = Round(SaldoPis * Fator101, 2)
    SaldoPis201 = SaldoPis - SaldoPis101
    '*****************************************************************************************************************************
    SaldoCofins101 = Round(SaldoCofins * Fator101, 2)
    SaldoCofins201 = SaldoCofins - SaldoCofins101
    '*****************************************************************************************************************************
    SQL = "DELETE LivSpedPisCofins1100" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    Data>=" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DELETE LivSpedPisCofins1500" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    Data>=" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    '********************************************* GERAR NOVO CREDITO ************************************************************
    '*****************************************************************************************************************************
    ExisteCredito = False
    '*****************************************************************************************************************************
    If SaldoPis < 0 Then
        '*************************************************************************************************************************
        '***************************************** DUPLICAR CREDITOS ANTERIORES **************************************************
        '*************************************************************************************************************************
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND    VlSaldo>0" + Chr(13)
        SQL = SQL + " ORDER BY DataBaseCredito,CodCred" + Chr(13)
        Set TblLivSpedPisDupl = AbreTabela.SqlSELECT(SQL)
        If Not (TblLivSpedPisDupl.EOF) Then
            TblLivSpedPisDupl.MoveFirst
            While Not (TblLivSpedPisDupl.EOF)
                '*****************************************************************************************************************
                ExisteCredito = True
                '*****************************************************************************************************************
                '********************************* PIS ***************************************************************************
                '*****************************************************************************************************************
                DataBaseCreditoPis = TblLivSpedPisDupl("DataBaseCredito")
                '*****************************************************************************************************************
                VlSaldoCredPis = TblLivSpedPisDupl("VlSaldo")
                '*****************************************************************************************************************
                CodCredPis = TblLivSpedPisDupl("CodCred")
                '*****************************************************************************************************************
                '********************************* COFINS ************************************************************************
                '*****************************************************************************************************************
                SQL = " SELECT *" + Chr(13)
                SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
                SQL = SQL + " WHERE  Registro=" + MSqlStr(TblLivSpedPisDupl("Registro")) + Chr(13)
                SQL = SQL + " AND    VlSaldo>0" + Chr(13)
                Set TblLivSpedCofinsDupl = AbreTabela.SqlSELECT(SQL)
                If Not (TblLivSpedCofinsDupl.EOF) Then
                    '*************************************************************************************************************
                    DataBaseCreditoCofins = TblLivSpedCofinsDupl("DataBaseCredito")
                    '*************************************************************************************************************
                    VlSaldoCredCofins = TblLivSpedCofinsDupl("VlSaldo")
                    '*************************************************************************************************************
                    CodCredCofins = TblLivSpedCofinsDupl("CodCred")
                    '*************************************************************************************************************
                End If
                '*****************************************************************************************************************
                SQL = " SELECT Registro FROM   LivSpedPisCofins1100" + Chr(13)
                SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCreditoCofins) + Chr(13)
                SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
                Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
                If TblCons1100.EOF Then
                    DataBaseCredito = DataBaseCreditoCofins
                    GoSub GeraRegistro
                End If
                Set TblCons1100 = Nothing
                '*****************************************************************************************************************
                If CodCredPis = "101" Then
                    Registro = Registro101
                Else
                    Registro = Registro201
                End If
                '*****************************************************************************************************************
                DataBaseCredito = DataBaseCreditoPis
                '*****************************************************************************************************************
                VlSaldoCred = VlSaldoCredPis
                '*****************************************************************************************************************
                CodCred = CodCredPis
                '*****************************************************************************************************************
                GoSub Ajusta1100
                '*****************************************************************************************************************
                DataBaseCredito = DataBaseCreditoCofins
                '*****************************************************************************************************************
                VlSaldoCred = VlSaldoCredCofins
                '*****************************************************************************************************************
                CodCred = CodCredCofins
                '*****************************************************************************************************************
                GoSub Ajusta1500
                '*****************************************************************************************************************
                TblLivSpedPisDupl.MoveNext
            Wend
        Else
            '*********************************************************************************************************************
            DataBaseCredito = MDataUlt(TblWorkEmp("Data"))
            '*********************************************************************************************************************
            GoSub GeraRegistro
            '*********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " VlSaldo=" + MSqlNum(Abs(SaldoPis101)) + Chr(13)
            SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " VlSaldo=" + MSqlNum(Abs(SaldoPis201)) + Chr(13)
            SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
            SQL = SQL + " VlSaldo=" + MSqlNum(Abs(SaldoCofins101)) + Chr(13)
            SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
            SQL = SQL + " VlSaldo=" + MSqlNum(Abs(SaldoCofins201)) + Chr(13)
            SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " SELECT *" + Chr(13)
            SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " ORDER BY DataBaseCredito,CodCred" + Chr(13)
            Set TblLivSpedPisDupl = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisDupl.EOF) Then
                TblLivSpedPisDupl.MoveFirst
                While Not (TblLivSpedPisDupl.EOF)
                    '*************************************************************************************************************
                    ExisteCredito = True
                    '*************************************************************************************************************
                    '********************************* PIS ***********************************************************************
                    '*************************************************************************************************************
                    DataBaseCreditoPis = TblLivSpedPisDupl("DataBaseCredito")
                    '*************************************************************************************************************
                    VlSaldoCredPis = TblLivSpedPisDupl("VlSaldo")
                    '*************************************************************************************************************
                    'Darlan 21/10/2020
                    If TblLivSpedPisDupl("CodCred") = "101" Then
                        If VlSaldoCredPis <> 0 Then VlSaldoCredPis = Round(VlrCreditoPis * Fator101, 2)
                    End If
                    If TblLivSpedPisDupl("CodCred") = "201" Then
                        If VlSaldoCredPis <> 0 Then VlSaldoCredPis = VlrCreditoPis - Round(VlrCreditoPis * Fator101, 2)
                    End If
                    '*************************************************************************************************************
                    CodCredPis = TblLivSpedPisDupl("CodCred")
                    '*************************************************************************************************************
                    VlSaldoCredCofins = 0
                    '*************************************************************************************************************
                    '***************************** COFINS ************************************************************************
                    '*************************************************************************************************************
                    SQL = " SELECT *" + Chr(13)
                    SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
                    SQL = SQL + " WHERE  Registro=" + MSqlStr(TblLivSpedPisDupl("Registro")) + Chr(13)
                    SQL = SQL + " AND    VlSaldo>0" + Chr(13)
                    Set TblLivSpedCofinsDupl = AbreTabela.SqlSELECT(SQL)
                    If Not (TblLivSpedCofinsDupl.EOF) Then
                        '*********************************************************************************************************
                        DataBaseCreditoCofins = TblLivSpedCofinsDupl("DataBaseCredito")
                        '*********************************************************************************************************
                        VlSaldoCredCofins = TblLivSpedCofinsDupl("VlSaldo")
                        '*********************************************************************************************************
                        'Darlan 21/10/2020
                        If TblLivSpedPisDupl("CodCred") = "101" Then
                            If VlSaldoCredCofins <> 0 Then VlSaldoCredCofins = Round(VlrCreditoCofins * Fator101, 2)
                        End If
                        If TblLivSpedPisDupl("CodCred") = "201" Then
                            If VlSaldoCredCofins <> 0 Then VlSaldoCredCofins = VlrCreditoCofins - Round(VlrCreditoCofins * Fator101, 2)
                        End If

                        '*********************************************************************************************************
                        CodCredCofins = TblLivSpedCofinsDupl("CodCred")
                        '*********************************************************************************************************
                    End If
                    '*************************************************************************************************************
                    SQL = " SELECT Registro FROM   LivSpedPisCofins1100" + Chr(13)
                    SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                    SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCreditoCofins) + Chr(13)
                    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                    SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
                    Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
                    If TblCons1100.EOF Then
                        DataBaseCredito = DataBaseCreditoCofins
                        GoSub GeraRegistro
                    End If
                    Set TblCons1100 = Nothing
                    '*************************************************************************************************************
                    If CodCredPis = "101" Then
                        Registro = Registro101
                    Else
                        Registro = Registro201
                    End If
                    '*************************************************************************************************************
                    DataBaseCredito = DataBaseCreditoPis
                    '*************************************************************************************************************
                    VlSaldoCred = VlSaldoCredPis
                    '*************************************************************************************************************
                    CodCred = CodCredPis
                    '*************************************************************************************************************
                    GoSub Ajusta1100
                    '*************************************************************************************************************
                    DataBaseCredito = DataBaseCreditoCofins
                    '*************************************************************************************************************
                    VlSaldoCred = VlSaldoCredCofins
                    '*************************************************************************************************************
                    CodCred = CodCredCofins
                    '*************************************************************************************************************
                    GoSub Ajusta1500
                    '*************************************************************************************************************
                    TblLivSpedPisDupl.MoveNext
                Wend
            End If
        End If
        Set TblLivSpedPisDupl = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT Registro FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
        If TblCons1100.EOF Then
            DataBaseCredito = MDataUlt(TblWorkEmp("Data"))
            GoSub GeraRegistro
        End If
        Set TblCons1100 = Nothing
        '*************************************************************************************************************************
        Exit Sub
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    '********************************************* PIS ***************************************************************************
    '*****************************************************************************************************************************
    '********************************************* CODCRED 101 *******************************************************************
    '*****************************************************************************************************************************
    If SaldoPis101 <= 0 Then
        '*************************************************************************************************************************
        VlSaldo101 = Abs(VlrCreditoPis101)
        VlCredDesc101 = VlrCreditoPis101 + SaldoPis101
        VlSaldo = VlSaldo101
        VlCredDesc = VlCredDesc101
        VlCrAproveitado = VlCredDesc
        DataBaseCredito = MDataUlt(TblWorkEmp("Data"))
        '*************************************************************************************************************************
        VlSaldoCred = VlSaldo101
        '*************************************************************************************************************************
        Registro = Registro101
        '*************************************************************************************************************************
        GoSub Ajusta1100
        '*************************************************************************************************************************
    Else
        '*************************************************************************************************************************
        VlSaldo101 = Abs(SaldoPis101)
        VlCredDesc101 = VlrCreditoPis101
        VlSaldoApr = VlSaldo101
        VlSaldo = 0
        '*************************************************************************************************************************
        VlSaldoCred = 0
        '*************************************************************************************************************************
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
        SQL = SQL + " AND    DataBaseCredito<" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
        SQL = SQL + " AND    VlSaldo>0" + Chr(13)
        SQL = SQL + " ORDER BY DataBaseCredito,Registro" + Chr(13)
        Set TblLivSpedPisCofinsApr = AbreTabela.SqlSELECT(SQL)
        If Not (TblLivSpedPisCofinsApr.EOF) Then
            TblLivSpedPisCofinsApr.MoveFirst
            While Not (TblLivSpedPisCofinsApr.EOF)
                '*****************************************************************************************************************
                CodCred = TblLivSpedPisCofinsApr("CodCred")
                '*****************************************************************************************************************
                DataBaseCredito = TblLivSpedPisCofinsApr("DataBaseCredito")
                '*****************************************************************************************************************
                VlSaldoCtrl = MVal(TblLivSpedPisCofinsApr("VlSaldo"))
                '*****************************************************************************************************************
                If VlSaldoApr > VlSaldoCtrl Then
                    VlAproveitado = VlSaldoCtrl
                    VlSaldoApr = VlSaldoApr - VlAproveitado
                Else
                    VlAproveitado = VlSaldoApr
                    VlSaldoApr = VlSaldoApr - VlAproveitado
                End If
                '*****************************************************************************************************************
                If VlAproveitado >= 0 Then
                    '*************************************************************************************************************
                    SQL = " SELECT Registro FROM   LivSpedPisCofins1100" + Chr(13)
                    SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                    SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCredito) + Chr(13)
                    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                    SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
                    Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons1100.EOF) Then
                        Registro = TblCons1100("Registro")
                    Else
                        DataBaseCredito = TblLivSpedPisCofinsApr("DataBaseCredito")
                        GoSub GeraRegistro
                    End If
                    Set TblCons1100 = Nothing
                    '*************************************************************************************************************
                    SQL = " SELECT Registro FROM   LivSpedPisCofins1100" + Chr(13)
                    SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                    SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCredito) + Chr(13)
                    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                    SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
                    Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons1100.EOF) Then
                        Registro101 = TblCons1100("Registro")
                    End If
                    Set TblCons1100 = Nothing
                    '*************************************************************************************************************
                    Registro = Registro101
                    '*************************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                    SQL = SQL + " VlSaldoAnterior=" + MSqlNum(VlSaldoCtrl) + Chr(13)
                    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '*************************************************************************************************************
                    Registro = Registro101
                    GoSub Ajusta1100
                    '*************************************************************************************************************
                    VlCredDesc = VlAproveitado
                    '*************************************************************************************************************
                    VlCrAproveitado = VlAproveitado
                    '*************************************************************************************************************
                    Registro = Registro101
                    GoSub Ajusta1100
                    '*************************************************************************************************************
                End If
                '*****************************************************************************************************************
                TblLivSpedPisCofinsApr.MoveNext
            Wend
        End If
        '*************************************************************************************************************************
        If VlSaldoApr <> 0 And VlSaldoApr < VlSaldo101 Then
            VlSaldo = VlSaldo101 - VlSaldoApr
            If VlCredDesc >= VlSaldo Then
                VlCredDesc = VlSaldo
            End If
            '*********************************************************************************************************************
            Registro = Registro101
            GoSub Ajusta1100
            '*********************************************************************************************************************
        End If
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    '********************************************* CODCRED 201 *******************************************************************
    '*****************************************************************************************************************************
    If CstEntrada = "53" Then
        If SaldoPis201 <= 0 Then
            '*********************************************************************************************************************
            VlSaldo201 = Abs(VlrCreditoPis201)
            VlCredDesc201 = VlrCreditoPis201 + SaldoPis201
            VlSaldo = VlSaldo201
            VlCredDesc = VlCredDesc201
            VlCrAproveitado = VlCredDesc
            DataBaseCredito = MDataUlt(TblWorkEmp("Data"))
            '*********************************************************************************************************************
            VlSaldoCred = VlSaldo201
            '*********************************************************************************************************************
            Registro = Registro201
            '*********************************************************************************************************************
            GoSub Ajusta1100
            '*********************************************************************************************************************
        Else
            '*********************************************************************************************************************
            VlSaldo201 = Abs(SaldoPis201)
            VlCredDesc201 = VlrCreditoPis201
            VlSaldoApr = VlSaldo201
            VlSaldo = 0
            '*********************************************************************************************************************
            VlSaldoCred = 0
            '*********************************************************************************************************************
            SQL = " SELECT *" + Chr(13)
            SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
            SQL = SQL + " AND    DataBaseCredito<" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
            SQL = SQL + " AND    VlSaldo>0" + Chr(13)
            SQL = SQL + " ORDER BY DataBaseCredito,Registro" + Chr(13)
            Set TblLivSpedPisCofinsApr = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofinsApr.EOF) Then
                TblLivSpedPisCofinsApr.MoveFirst
                While Not (TblLivSpedPisCofinsApr.EOF)
                    '*************************************************************************************************************
                    CodCred = TblLivSpedPisCofinsApr("CodCred")
                    '*************************************************************************************************************
                    DataBaseCredito = TblLivSpedPisCofinsApr("DataBaseCredito")
                    '*************************************************************************************************************
                    VlSaldoCtrl = MVal(TblLivSpedPisCofinsApr("VlSaldo"))
                    '*************************************************************************************************************
                    If VlSaldoApr > VlSaldoCtrl Then
                        VlAproveitado = VlSaldoCtrl
                        VlSaldoApr = VlSaldoApr - VlAproveitado
                    Else
                        VlAproveitado = VlSaldoApr
                        VlSaldoApr = VlSaldoApr - VlAproveitado
                    End If
                    '*************************************************************************************************************
                    If VlAproveitado >= 0 Then
                        '*********************************************************************************************************
                        SQL = " SELECT Registro FROM   LivSpedPisCofins1100" + Chr(13)
                        SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                        SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCredito) + Chr(13)
                        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
                        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons1100.EOF) Then
                            Registro = TblCons1100("Registro")
                        Else
                            DataBaseCredito = TblLivSpedPisCofinsApr("DataBaseCredito")
                            GoSub GeraRegistro
                        End If
                        Set TblCons1100 = Nothing
                        '*********************************************************************************************************
                        SQL = " SELECT Registro FROM   LivSpedPisCofins1100" + Chr(13)
                        SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                        SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCredito) + Chr(13)
                        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
                        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons1100.EOF) Then
                            Registro201 = TblCons1100("Registro")
                        End If
                        Set TblCons1100 = Nothing
                        '*********************************************************************************************************
                        Registro = Registro201
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                        SQL = SQL + " VlSaldoAnterior=" + MSqlNum(VlSaldoCtrl) + Chr(13)
                        SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        Registro = Registro201
                        GoSub Ajusta1100
                        '*********************************************************************************************************
                        VlCredDesc = VlAproveitado
                        '*********************************************************************************************************
                        VlCrAproveitado = VlAproveitado
                        '*********************************************************************************************************
                        Registro = Registro201
                        GoSub Ajusta1100
                        '*********************************************************************************************************
                    End If
                    '*************************************************************************************************************
                    TblLivSpedPisCofinsApr.MoveNext
                    '*************************************************************************************************************
                Wend
            End If
            '*********************************************************************************************************************
            If VlSaldoApr <> 0 And VlSaldoApr < VlSaldo201 Then
                VlSaldo = VlSaldo201 - VlSaldoApr
                If VlCredDesc >= VlSaldo Then
                    VlCredDesc = VlSaldo
                End If
                '*****************************************************************************************************************
                Registro = Registro201
                GoSub Ajusta1100
                '*****************************************************************************************************************
            End If
            '*********************************************************************************************************************
        End If
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    '********************************************* COFINS ************************************************************************
    '*****************************************************************************************************************************
    '********************************************* CODCRED 101 *******************************************************************
    '*****************************************************************************************************************************
    If SaldoCofins101 <= 0 Then
        '*************************************************************************************************************************
        VlSaldo101 = Abs(VlrCreditoCofins101)
        VlCredDesc101 = VlrCreditoCofins101 + SaldoCofins101
        VlSaldo = VlSaldo101
        VlCredDesc = VlCredDesc101
        VlCrAproveitado = VlCredDesc
        DataBaseCredito = MDataUlt(TblWorkEmp("Data"))
        '*************************************************************************************************************************
        VlSaldoCred = VlSaldo101
        '*************************************************************************************************************************
        Registro = Registro101
        '*************************************************************************************************************************
        GoSub Ajusta1500
        '*************************************************************************************************************************
    Else
        '*************************************************************************************************************************
        VlSaldo101 = Abs(SaldoCofins101)
        VlCredDesc101 = VlrCreditoCofins101
        VlSaldoApr = VlSaldo101
        VlSaldo = 0
        '*************************************************************************************************************************
        VlSaldoCred = 0
        '*************************************************************************************************************************
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
        SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
        SQL = SQL + " AND    DataBaseCredito<" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
        SQL = SQL + " AND    VlSaldo>0" + Chr(13)
        SQL = SQL + " ORDER BY DataBaseCredito,Registro" + Chr(13)
        Set TblLivSpedPisCofinsApr = AbreTabela.SqlSELECT(SQL)
        If Not (TblLivSpedPisCofinsApr.EOF) Then
            TblLivSpedPisCofinsApr.MoveFirst
            While Not (TblLivSpedPisCofinsApr.EOF)
                '*****************************************************************************************************************
                CodCred = TblLivSpedPisCofinsApr("CodCred")
                '*****************************************************************************************************************
                DataBaseCredito = TblLivSpedPisCofinsApr("DataBaseCredito")
                '*****************************************************************************************************************
                VlSaldoCtrl = MVal(TblLivSpedPisCofinsApr("VlSaldo"))
                '*****************************************************************************************************************
                If VlSaldoApr > VlSaldoCtrl Then
                    VlAproveitado = VlSaldoCtrl
                    VlSaldoApr = VlSaldoApr - VlAproveitado
                Else
                    VlAproveitado = VlSaldoApr
                    VlSaldoApr = VlSaldoApr - VlAproveitado
                End If
                '*****************************************************************************************************************
                If VlAproveitado >= 0 Then
                    '*************************************************************************************************************
                    SQL = " SELECT Registro FROM   LivSpedPisCofins1500" + Chr(13)
                    SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                    SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCredito) + Chr(13)
                    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                    SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
                    Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons1500.EOF) Then
                        Registro = TblCons1500("Registro")
                    Else
                        DataBaseCredito = TblLivSpedPisCofinsApr("DataBaseCredito")
                        GoSub GeraRegistro
                    End If
                    Set TblCons1500 = Nothing
                    '*************************************************************************************************************
                    SQL = " SELECT Registro FROM   LivSpedPisCofins1500" + Chr(13)
                    SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                    SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCredito) + Chr(13)
                    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                    SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
                    Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons1500.EOF) Then
                        Registro101 = TblCons1500("Registro")
                    End If
                    Set TblCons1500 = Nothing
                    '*************************************************************************************************************
                    Registro = Registro101
                    '*************************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                    SQL = SQL + " VlSaldoAnterior=" + MSqlNum(VlSaldoCtrl) + Chr(13)
                    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '*************************************************************************************************************
                    Registro = Registro101
                    GoSub Ajusta1500
                    '*************************************************************************************************************
                    VlCredDesc = VlAproveitado
                    '*************************************************************************************************************
                    VlCrAproveitado = VlAproveitado
                    '*************************************************************************************************************
                    Registro = Registro101
                    GoSub Ajusta1500
                    '*************************************************************************************************************
                End If
                '*****************************************************************************************************************
                TblLivSpedPisCofinsApr.MoveNext
                '*****************************************************************************************************************
            Wend
        End If
        '*************************************************************************************************************************
        If VlSaldoApr <> 0 And VlSaldoApr < VlSaldo101 Then
            VlSaldo = VlSaldo101 - VlSaldoApr
            If VlCredDesc >= VlSaldo Then
                VlCredDesc = VlSaldo
            End If
            '*********************************************************************************************************************
            Registro = Registro101
            GoSub Ajusta1500
            '*********************************************************************************************************************
        End If
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    '********************************************* CODCRED 201 *******************************************************************
    '*****************************************************************************************************************************
    If CstEntrada = "53" Then
        If SaldoCofins201 <= 0 Then
            '*********************************************************************************************************************
            VlSaldo201 = Abs(VlrCreditoCofins201)
            VlCredDesc201 = VlrCreditoCofins201 + SaldoCofins201
            VlSaldo = VlSaldo201
            VlCredDesc = VlCredDesc201
            VlCrAproveitado = VlCredDesc
            DataBaseCredito = MDataUlt(TblWorkEmp("Data"))
            '*********************************************************************************************************************
            VlSaldoCred = VlSaldo201
            '*********************************************************************************************************************
            Registro = Registro201
            GoSub Ajusta1500
            '*********************************************************************************************************************
        Else
            '*********************************************************************************************************************
            VlSaldo201 = Abs(SaldoCofins201)
            VlCredDesc201 = VlrCreditoCofins201
            VlSaldoApr = VlSaldo201
            VlSaldo = 0
            '*********************************************************************************************************************
            VlSaldoCred = 0
            '*********************************************************************************************************************
            SQL = " SELECT *" + Chr(13)
            SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
            SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
            SQL = SQL + " AND    DataBaseCredito<" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
            SQL = SQL + " AND    VlSaldo>0" + Chr(13)
            SQL = SQL + " ORDER BY DataBaseCredito,Registro" + Chr(13)
            Set TblLivSpedPisCofinsApr = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofinsApr.EOF) Then
                TblLivSpedPisCofinsApr.MoveFirst
                While Not (TblLivSpedPisCofinsApr.EOF)
                    '*************************************************************************************************************
                    CodCred = TblLivSpedPisCofinsApr("CodCred")
                    '*************************************************************************************************************
                    DataBaseCredito = TblLivSpedPisCofinsApr("DataBaseCredito")
                    '*************************************************************************************************************
                    VlSaldoCtrl = MVal(TblLivSpedPisCofinsApr("VlSaldo"))
                    '*************************************************************************************************************
                    If VlSaldoApr > VlSaldoCtrl Then
                        VlAproveitado = VlSaldoCtrl
                        VlSaldoApr = VlSaldoApr - VlAproveitado
                    Else
                        VlAproveitado = VlSaldoApr
                        VlSaldoApr = VlSaldoApr - VlAproveitado
                    End If
                    '*************************************************************************************************************
                    If VlAproveitado >= 0 Then
                        '*********************************************************************************************************
                        SQL = " SELECT Registro FROM   LivSpedPisCofins1500" + Chr(13)
                        SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                        SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCredito) + Chr(13)
                        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
                        Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons1500.EOF) Then
                            Registro = TblCons1500("Registro")
                        Else
                            DataBaseCredito = TblLivSpedPisCofinsApr("DataBaseCredito")
                            GoSub GeraRegistro
                        End If
                        Set TblCons1500 = Nothing
                        '*********************************************************************************************************
                        SQL = " SELECT Registro FROM   LivSpedPisCofins1500" + Chr(13)
                        SQL = SQL + " WHERE  Data=" + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                        SQL = SQL + " AND    DataBaseCredito=" + MSqlDat(DataBaseCredito) + Chr(13)
                        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
                        Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons1500.EOF) Then
                            Registro201 = TblCons1500("Registro")
                        End If
                        Set TblCons1500 = Nothing
                        '*********************************************************************************************************
                        Registro = Registro201
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                        SQL = SQL + " VlSaldoAnterior=" + MSqlNum(VlSaldoCtrl) + Chr(13)
                        SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        Registro = Registro201
                        GoSub Ajusta1500
                        '*********************************************************************************************************
                        VlCredDesc = VlAproveitado
                        '*********************************************************************************************************
                        VlCrAproveitado = VlAproveitado
                        '*********************************************************************************************************
                        Registro = Registro201
                        GoSub Ajusta1500
                        '*********************************************************************************************************
                    End If
                    '*************************************************************************************************************
                    TblLivSpedPisCofinsApr.MoveNext
                    '*************************************************************************************************************
                Wend
            End If
            '*********************************************************************************************************************
            If VlSaldoApr <> 0 And VlSaldoApr < VlSaldo201 Then
                VlSaldo = VlSaldo201 - VlSaldoApr
                If VlCredDesc >= VlSaldo Then
                    VlCredDesc = VlSaldo
                End If
                '*****************************************************************************************************************
                Registro = Registro201
                GoSub Ajusta1500
                '*****************************************************************************************************************
            End If
            '*********************************************************************************************************************
        End If
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Exit Sub
    '*****************************************************************************************************************************
Ajusta1100:
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlCredApu=VlSaldoAnterior+" + MSqlNum(VlSaldoCred) + "," + Chr(13)
    SQL = SQL + " VlCredDescEfd=" + MSqlNum(VlCredDesc) + " " + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SdCredDispEfd=Vltotcredapu-VlcredDescPaant-Vlcredperpaant-VlcredDCOmppaant" + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd=" + MSqlNum(VlCredDesc) + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlCrAproveitado=" + MSqlNum(VlCrAproveitado) + "," + Chr(13)
    SQL = SQL + " VlSaldo=VlCredApu-" + MSqlNum(VlCrAproveitado) + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Return
    '*****************************************************************************************************************************
Ajusta1500:
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlCredApu=VlSaldoAnterior+" + MSqlNum(VlSaldoCred) + "," + Chr(13)
    SQL = SQL + " VlCredDescEfd=" + MSqlNum(VlCredDesc) + " " + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SdCredDispEfd=Vltotcredapu-VlcredDescPaant-Vlcredperpaant-VlcredDCOmppaant" + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd=" + MSqlNum(VlCredDesc) + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlCrAproveitado=" + MSqlNum(VlCrAproveitado) + "," + Chr(13)
    SQL = SQL + " VlSaldo=VlCredApu-" + MSqlNum(VlCrAproveitado) + Chr(13)
    SQL = SQL + " WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND    Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Return
    '*****************************************************************************************************************************
GeraRegistro:
    '*****************************************************************************************************************************
    SQL = " SELECT MAX(Registro) AS Registro FROM   LivSpedPisCofins1100 WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
    Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
    Set TblConsReg = Nothing
    '*****************************************************************************************************************************
    Registro = EmpConsolidado + Mid(Registro, 3)
    Registro101 = Registro
    '*****************************************************************************************************************************
    SQL = "INSERT INTO LivSpedPisCofins1100(" + Chr(13)
    SQL = SQL + "Registro," + Chr(13)
    SQL = SQL + "Empresa," + Chr(13)
    SQL = SQL + "Data," + Chr(13)
    SQL = SQL + "DataBaseCredito," + Chr(13)
    SQL = SQL + "OrigCred," + Chr(13)
    SQL = SQL + "CnpjSuc," + Chr(13)
    SQL = SQL + "CodCred," + Chr(13)
    SQL = SQL + "VlCredApu," + Chr(13)
    SQL = SQL + "VlCredExtApu," + Chr(13)
    SQL = SQL + "Vltotcredapu," + Chr(13)
    SQL = SQL + "VlcredDescPaant," + Chr(13)
    SQL = SQL + "Vlcredperpaant," + Chr(13)
    SQL = SQL + "VlcredDCOmppaant," + Chr(13)
    SQL = SQL + "SDCReDDispefd," + Chr(13)
    SQL = SQL + "VlcredDescEfd," + Chr(13)
    SQL = SQL + "VlcredpeRefD," + Chr(13)
    SQL = SQL + "VlcredDCOmpefd," + Chr(13)
    SQL = SQL + "Vlcredtrans," + Chr(13)
    SQL = SQL + "Vlcredout," + Chr(13)
    SQL = SQL + "SldCredFim," + Chr(13)
    SQL = SQL + "VlCrAproveitado," + Chr(13)
    SQL = SQL + "VlSaldo," + Chr(13)
    SQL = SQL + "VlSaldoAnterior )               " + Chr(13)
    SQL = SQL + "VALUES(                    " + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)
    SQL = SQL + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + MSqlDat(DataBaseCredito) + "," + Chr(13)
    SQL = SQL + "'01'," + Chr(13)
    SQL = SQL + "''," + Chr(13)
    SQL = SQL + MSqlStr("101") + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "INSERT INTO LivSpedPisCofins1500(" + Chr(13)
    SQL = SQL + "Registro," + Chr(13)
    SQL = SQL + "Empresa," + Chr(13)
    SQL = SQL + "Data," + Chr(13)
    SQL = SQL + "DataBaseCredito," + Chr(13)
    SQL = SQL + "OrigCred," + Chr(13)
    SQL = SQL + "CnpjSuc," + Chr(13)
    SQL = SQL + "CodCred," + Chr(13)
    SQL = SQL + "VlCredApu," + Chr(13)
    SQL = SQL + "VlCredExtApu," + Chr(13)
    SQL = SQL + "Vltotcredapu," + Chr(13)
    SQL = SQL + "VlcredDescPaant," + Chr(13)
    SQL = SQL + "Vlcredperpaant," + Chr(13)
    SQL = SQL + "VlcredDCOmppaant," + Chr(13)
    SQL = SQL + "SDCReDDispefd," + Chr(13)
    SQL = SQL + "VlcredDescEfd," + Chr(13)
    SQL = SQL + "VlcredpeRefD," + Chr(13)
    SQL = SQL + "VlcredDCOmpefd," + Chr(13)
    SQL = SQL + "Vlcredtrans," + Chr(13)
    SQL = SQL + "Vlcredout," + Chr(13)
    SQL = SQL + "SldCredFim," + Chr(13)
    SQL = SQL + "VlCrAproveitado," + Chr(13)
    SQL = SQL + "VlSaldo," + Chr(13)
    SQL = SQL + "VlSaldoAnterior )               " + Chr(13)
    SQL = SQL + "VALUES(                    " + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)
    SQL = SQL + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + MSqlDat(DataBaseCredito) + "," + Chr(13)
    SQL = SQL + "'01'," + Chr(13)
    SQL = SQL + "''," + Chr(13)
    SQL = SQL + MSqlStr("101") + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If CstEntrada = "53" Then
        '*************************************************************************************************************************
        Registro = MFormat(MVal(Registro) + 1, "##########")
        '*************************************************************************************************************************
        Registro = EmpConsolidado + Mid(Registro, 3)
        Registro201 = Registro
        '*************************************************************************************************************************
        SQL = "INSERT INTO LivSpedPisCofins1100(" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Empresa," + Chr(13)
        SQL = SQL + "Data," + Chr(13)
        SQL = SQL + "DataBaseCredito," + Chr(13)
        SQL = SQL + "OrigCred," + Chr(13)
        SQL = SQL + "CnpjSuc," + Chr(13)
        SQL = SQL + "CodCred," + Chr(13)
        SQL = SQL + "VlCredApu," + Chr(13)
        SQL = SQL + "VlCredExtApu," + Chr(13)
        SQL = SQL + "Vltotcredapu," + Chr(13)
        SQL = SQL + "VlcredDescPaant," + Chr(13)
        SQL = SQL + "Vlcredperpaant," + Chr(13)
        SQL = SQL + "VlcredDCOmppaant," + Chr(13)
        SQL = SQL + "SDCReDDispefd," + Chr(13)
        SQL = SQL + "VlcredDescEfd," + Chr(13)
        SQL = SQL + "VlcredpeRefD," + Chr(13)
        SQL = SQL + "VlcredDCOmpefd," + Chr(13)
        SQL = SQL + "Vlcredtrans," + Chr(13)
        SQL = SQL + "Vlcredout," + Chr(13)
        SQL = SQL + "SldCredFim," + Chr(13)
        SQL = SQL + "VlCrAproveitado," + Chr(13)
        SQL = SQL + "VlSaldo," + Chr(13)
        SQL = SQL + "VlSaldoAnterior )               " + Chr(13)
        SQL = SQL + "VALUES(                    " + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)
        SQL = SQL + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataBaseCredito) + "," + Chr(13)
        SQL = SQL + "'01'," + Chr(13)
        SQL = SQL + "''," + Chr(13)
        SQL = SQL + MSqlStr("201") + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "INSERT INTO LivSpedPisCofins1500(" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Empresa," + Chr(13)
        SQL = SQL + "Data," + Chr(13)
        SQL = SQL + "DataBaseCredito," + Chr(13)
        SQL = SQL + "OrigCred," + Chr(13)
        SQL = SQL + "CnpjSuc," + Chr(13)
        SQL = SQL + "CodCred," + Chr(13)
        SQL = SQL + "VlCredApu," + Chr(13)
        SQL = SQL + "VlCredExtApu," + Chr(13)
        SQL = SQL + "Vltotcredapu," + Chr(13)
        SQL = SQL + "VlcredDescPaant," + Chr(13)
        SQL = SQL + "Vlcredperpaant," + Chr(13)
        SQL = SQL + "VlcredDCOmppaant," + Chr(13)
        SQL = SQL + "SDCReDDispefd," + Chr(13)
        SQL = SQL + "VlcredDescEfd," + Chr(13)
        SQL = SQL + "VlcredpeRefD," + Chr(13)
        SQL = SQL + "VlcredDCOmpefd," + Chr(13)
        SQL = SQL + "Vlcredtrans," + Chr(13)
        SQL = SQL + "Vlcredout," + Chr(13)
        SQL = SQL + "SldCredFim," + Chr(13)
        SQL = SQL + "VlCrAproveitado," + Chr(13)
        SQL = SQL + "VlSaldo," + Chr(13)
        SQL = SQL + "VlSaldoAnterior )               " + Chr(13)
        SQL = SQL + "VALUES(                    " + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)
        SQL = SQL + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataBaseCredito) + "," + Chr(13)
        SQL = SQL + "'01'," + Chr(13)
        SQL = SQL + "''," + Chr(13)
        SQL = SQL + MSqlStr("201") + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Return
End Sub
Private Sub Registro_M100()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M100 ****************************************************************
    '****************************************************************************************************************************
    Dim IndCodCredito As String
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M100 "
    LblMns.Caption = "M100-Credito de PisPasep": DoEvents
    '****************************************************************************************************************************
    TotVlCred = 0
    TotVlCredDeb = 0
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM105" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  TO_NUMBER(MAX(Registro)) + 1 AS Registro FROM LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = EmpConsolidado + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M100 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
    SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
    SQL = SQL + " A.AliqPis AS AliqPis," + Chr(13)
    SQL = SQL + " DECODE(C.CodCred,'101',ROUND(SUM(A.BasePis * " + MSqlNum(Fator101) + "),2),SUM(A.BasePis) - ROUND(SUM(A.BasePis * " + MSqlNum(Fator101) + "),2)) AS BasePis," + Chr(13)
    SQL = SQL + " DECODE(C.CodCred,'101',ROUND(SUM(A.Pis * " + MSqlNum(Fator101) + "),2),SUM(A.Pis) - ROUND(SUM(A.Pis * " + MSqlNum(Fator101) + "),2)) AS Pis" + Chr(13)
    SQL = SQL + " FROM  " + TabLivSpedPisCofinsApur + " A," + Chr(13)
    SQL = SQL + "       LivSpedPisCofinsClasCred C" + Chr(13)
    SQL = SQL + " WHERE A.CstPis=C.Cst" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.AliqPis=C.Aliquota" + Chr(13)
    SQL = SQL + " AND   A.CstPis BETWEEN '50' AND '66'" + Chr(13)
    SQL = SQL + " AND   A.AliqPis > 0" + Chr(13)
    SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   A.Origem NOT IN ('C120')" + Chr(13)
    SQL = SQL + " AND   NOT EXISTS (SELECT 1 FROM  " + TabLivSpedPisCofinsApur + " LV" + Chr(13)
    SQL = SQL + "                   WHERE LV.ORIGEM = 'C120'" + Chr(13)
    SQL = SQL + "                   AND   LV.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + "                   AND   LV.RegFiscal = A.RegFiscal " + Chr(13)
    SQL = SQL + "                   AND   LV.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " AND   C.CodCred NOT IN ('108','208','308')" + Chr(13)
    SQL = SQL + " GROUP BY DECODE(A.Origem,'F800','1','0')," + Chr(13)
    SQL = SQL + " C.CodCred," + Chr(13)
    SQL = SQL + " A.AliqPis" + Chr(13)
    SQL = SQL + " UNION ALL" + Chr(13)
    SQL = SQL + " SELECT DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
    SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
    SQL = SQL + " A.AliqPis AS AliqPis," + Chr(13)
    SQL = SQL + " DECODE(C.CodCred,'101',ROUND(SUM(A.BasePis * " + MSqlNum(Fator101) + "),2),SUM(A.BasePis) - ROUND(SUM(A.BasePis * " + MSqlNum(Fator101) + "),2)) AS BasePis," + Chr(13)
    SQL = SQL + " DECODE(C.CodCred,'101',ROUND(SUM(A.Pis * " + MSqlNum(Fator101) + "),2),SUM(A.Pis) - ROUND(SUM(A.Pis * " + MSqlNum(Fator101) + "),2)) AS Pis" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
    SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
    SQL = SQL + " WHERE A.CstPis = C.Cst" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.AliqPis=C.Aliquota" + Chr(13)
    SQL = SQL + " AND   A.CstPis BETWEEN '50' AND '66'" + Chr(13)
    SQL = SQL + " AND   A.AliqPis > 0" + Chr(13)
    SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   C.CodCred IN ('108','208','308')" + Chr(13)
    SQL = SQL + " AND   A.Origem IN ('C120')" + Chr(13)
    SQL = SQL + " GROUP BY DECODE(A.Origem,'F800','1','0')," + Chr(13)
    SQL = SQL + " C.CodCred," + Chr(13)
    SQL = SQL + " A.AliqPis" + Chr(13)
    SQL = SQL + " ORDER BY IndCredOri," + Chr(13)
    SQL = SQL + " CodCred," + Chr(13)
    SQL = SQL + " AliqPis" + Chr(13)
    Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM100.EOF) Then
        TblConsM100.MoveFirst
        While Not (TblConsM100.EOF)
            GoSub M100
            '********************************************************************************************************************
            '************************************* REGISTRO M105 ****************************************************************
            '********************************************************************************************************************
            SQL = " SELECT A.BaseCred AS BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
            SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
            SQL = SQL + " A.AliqPis AS AliqPis," + Chr(13)
            SQL = SQL + " A.CstPis AS CstPis," + Chr(13)
            SQL = SQL + " SUM(A.BasePis) AS BasePisTot," + Chr(13)
            SQL = SQL + " ROUND(SUM(A.BasePis*A.AliqPis/100),2) AS PisTot," + Chr(13)
            SQL = SQL + " CASE WHEN C.CodCred = '101'" + Chr(13)
            SQL = SQL + "      THEN ROUND(SUM(A.BasePis * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      ELSE SUM(A.BasePis) - ROUND(SUM(A.BasePis * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      END  AS BasePis," + Chr(13)
            SQL = SQL + " CASE WHEN C.CodCred = '101'" + Chr(13)
            SQL = SQL + "      THEN ROUND(SUM(A.BasePis * A.AliqPis / 100 * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      ELSE SUM(A.BasePis * A.AliqPis / 100) - ROUND(SUM(A.BasePis * A.AliqPis / 100 * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      END  AS Pis" + Chr(13)
            SQL = SQL + " FROM  " + TabLivSpedPisCofinsApur + " A," + Chr(13)
            SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
            SQL = SQL + " WHERE A.CstPis = C.Cst" + Chr(13)
            SQL = SQL + " AND   A.AliqPis = C.Aliquota" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstPis BETWEEN '50' AND '66'" + Chr(13)
            SQL = SQL + " AND   A.AliqPis > 0" + Chr(13)
            SQL = SQL + " AND   DECODE(A.Origem,'F800','1','0') = '0'" + Chr(13)
            SQL = SQL + " AND   C.CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
            SQL = SQL + " AND   A.AliqPis = " + MSqlNum(TblConsM100("AliqPis")) + Chr(13)
            SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   C.CodCred NOT IN ('108','208','308')" + Chr(13)
            SQL = SQL + " AND   A.Origem NOT IN ('C120')" + Chr(13)
            SQL = SQL + " AND   NOT EXISTS (SELECT 1 FROM  " + TabLivSpedPisCofinsApur + " LV" + Chr(13)
            SQL = SQL + "                   WHERE LV.ORIGEM = 'C120'" + Chr(13)
            SQL = SQL + "                   AND   LV.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + "                   AND   LV.RegFiscal = A.RegFiscal" + Chr(13)
            SQL = SQL + "                   AND   LV.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + "                  )" + Chr(13)
            SQL = SQL + " GROUP BY A.BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0')," + Chr(13)
            SQL = SQL + " C.CodCred," + Chr(13)
            SQL = SQL + " A.AliqPis," + Chr(13)
            SQL = SQL + " A.CstPis" + Chr(13)
            SQL = SQL + " UNION ALL" + Chr(13)
            SQL = SQL + " SELECT NVL(A.BaseCred,'00') AS BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
            SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
            SQL = SQL + " A.AliqPis AS AliqPis," + Chr(13)
            SQL = SQL + " A.CstPis AS CstPis," + Chr(13)
            SQL = SQL + " SUM(A.BasePis) AS BasePisTot," + Chr(13)
            SQL = SQL + " ROUND(SUM(A.BasePis*A.AliqPis/100),2) AS PisTot," + Chr(13)
            SQL = SQL + " CASE WHEN C.CodCred = '101'" + Chr(13)
            SQL = SQL + "      THEN ROUND(SUM(A.BasePis * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      ELSE SUM(A.BasePis) - ROUND(SUM(A.BasePis * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      END AS BasePis," + Chr(13)
            SQL = SQL + " CASE WHEN C.CodCred = '101'" + Chr(13)
            SQL = SQL + "      THEN ROUND(SUM(A.BasePis * A.AliqPis / 100 * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      ELSE SUM(A.BasePis * A.AliqPis / 100) - ROUND(SUM(A.BasePis * A.AliqPis / 100 * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      END  AS Pis" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
            SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
            SQL = SQL + " WHERE A.CstPis = C.Cst" + Chr(13)
            SQL = SQL + " AND   A.AliqPis = C.Aliquota" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstPis BETWEEN '50' AND '66'" + Chr(13)
            SQL = SQL + " AND   A.AliqPis > 0" + Chr(13)
            SQL = SQL + " AND   DECODE(A.Origem,'F800','1','0') = '0'" + Chr(13)
            SQL = SQL + " AND   C.CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
            SQL = SQL + " AND   A.AliqPis = " + MSqlNum(TblConsM100("AliqPis")) + Chr(13)
            SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   C.CodCred in ('108','208','308')" + Chr(13)
            SQL = SQL + " AND   A.Origem in ('C120') " + Chr(13)
            SQL = SQL + " GROUP BY A.BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0')," + Chr(13)
            SQL = SQL + " C.CodCred," + Chr(13)
            SQL = SQL + " A.AliqPis," + Chr(13)
            SQL = SQL + " A.CstPis" + Chr(13)
            SQL = SQL + " ORDER BY BaseCred," + Chr(13)
            SQL = SQL + " IndCredOri," + Chr(13)
            SQL = SQL + " CodCred," + Chr(13)
            SQL = SQL + " AliqPis," + Chr(13)
            SQL = SQL + " CstPis" + Chr(13)
            Set TblConsM105 = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblConsM105.EOF) Then
                TblConsM105.MoveFirst
                While Not (TblConsM105.EOF)
                    GoSub M105
                    TblConsM105.MoveNext
                Wend
            End If
            Set TblConsM105 = Nothing
            '********************************************************************************************************************
            TblConsM100.MoveNext
        Wend
    End If
    Set TblConsM100 = Nothing
    Exit Sub
M100:
    '****************************************************************************************************************************
    Registro = PFormat(Registro + 1, "##########")
    '****************************************************************************************************************************
    VlBcPis = TblConsM100("BasePis")
    '****************************************************************************************************************************
    VlCred = Round(VlBcPis * TblConsM100("AliqPis") / 100, 2)
    '****************************************************************************************************************************
    TotVlCred = TotVlCred + VlCred
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlrCredPis) AS Total FROM LivSpedPisCofinsF800" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF800 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    VlCred = VlCred + MVal(TotalF800)
    TotVlCred = TotVlCred + MVal(TotalF800)
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM100 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " CodCred," + Chr(13)
    SQL = SQL + " IndCredOri," + Chr(13)
    SQL = SQL + " VlBcPis," + Chr(13)
    SQL = SQL + " AliqPis," + Chr(13)
    SQL = SQL + " QuantBcPis," + Chr(13)
    SQL = SQL + " AliqPisQuant," + Chr(13)
    SQL = SQL + " VlCred," + Chr(13)
    SQL = SQL + " VlAjusAcres," + Chr(13)
    SQL = SQL + " VlAjusReduc," + Chr(13)
    SQL = SQL + " VlCredDif," + Chr(13)
    SQL = SQL + " VlCredDisp," + Chr(13)
    SQL = SQL + " IndDescCred," + Chr(13)
    SQL = SQL + " VlCredDesc," + Chr(13)
    SQL = SQL + " SldCred )" + Chr(13)
    SQL = SQL + " VALUES (" + Chr(13)
    If Indicador = "0" Then
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
        SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
        SQL = SQL + MSqlStr(TblConsM100("CodCred")) + "," + Chr(13)                    'CodCred
        SQL = SQL + MSqlStr(TblConsM100("IndCredOri")) + "," + Chr(13)                 'IndCredOri
        SQL = SQL + MSqlNum(VlBcPis) + "," + Chr(13)                                   'VlBcPis
        SQL = SQL + MSqlNum(TblConsM100("AliqPis")) + "," + Chr(13)                    'AliqPis
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcPis
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'AliqPisQuant
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCred
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusAcres
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusReduc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlCredDif
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCredDisp
        SQL = SQL + MSqlStr(Indicador) + "," + Chr(13)                                 'IndDescCred
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCredDesc
        SQL = SQL + MSqlNum(0) + ")" + Chr(13)                                         'SldCred
    Else
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
        SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
        SQL = SQL + MSqlStr(TblConsM100("CodCred")) + "," + Chr(13)                    'CodCred
        SQL = SQL + MSqlStr(TblConsM100("IndCredOri")) + "," + Chr(13)                 'IndCredOri
        SQL = SQL + MSqlNum(VlBcPis) + "," + Chr(13)                                   'VlBcPis
        SQL = SQL + MSqlNum(TblConsM100("AliqPis")) + "," + Chr(13)                    'AliqPis
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcPis
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'AliqPisQuant
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCred
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusAcres
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusReduc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlCredDif
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCredDisp
        If TblConsM100("CodCred") = "101" Then
           If VlrDebitoPis101 - VlCred > 0 Then
                IndCodCredito = "0"
                SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)                     'IndDescCred
                SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                            'VlCredDesc
                Saldo = 0
                VlrDebitoPis101 = VlrDebitoPis101 - VlCred
                TotVlCredDeb = TotVlCredDeb + VlCred
           Else
                IndCodCredito = Indicador
                SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)                     'IndDescCred
                SQL = SQL + MSqlNum(VlrDebitoPis101) + "," + Chr(13)                   'VlCredDesc
                Saldo = VlCred - VlrDebitoPis101
                If VlrDebitoPis101 <> 0 Then
                    TotVlCredDeb = TotVlCredDeb + VlrDebitoPis101
                End If
                VlrDebitoPis101 = 0
           End If
        End If
        If TblConsM100("CodCred") = "201" Then
           If VlrDebitoPis201 - VlCred > 0 Then
                IndCodCredito = "0"
                SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)                     'IndDescCred
                SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                            'VlCredDesc
                Saldo = 0
                VlrDebitoPis201 = VlrDebitoPis201 - VlCred
                TotVlCredDeb = TotVlCredDeb + VlCred
           Else
                IndCodCredito = Indicador
                SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)                     'IndDescCred
                SQL = SQL + MSqlNum(VlrDebitoPis201) + "," + Chr(13)                   'VlCredDesc
                Saldo = VlCred - VlrDebitoPis201
                If VlrDebitoPis201 <> 0 Then
                    TotVlCredDeb = TotVlCredDeb + VlrDebitoPis201
                End If
                VlrDebitoPis201 = 0
           End If
        End If
        SQL = SQL + MSqlNum(Saldo) + ")" + Chr(13)                                     'SldCred
    End If
    AbreTabela.SqlSELECT (SQL)
    Return
M105:
    '****************************************************************************************************************************
    If Total <> 0 Or VlCred <> 0 Then
        VlBcPisCum = Round(MVal(TblConsM105("BasePis")) * FatorCum, 2)
        VlBcPisCumTot = Round(MVal(TblConsM105("BasePisTot")) * FatorCum, 2)
        VlBcPisNc = MVal(TblConsM105("BasePis")) - VlBcPisCum
        VlBcPisNcTot = MVal(TblConsM105("BasePisTot")) - VlBcPisCumTot
        '************************************************************************************************************************
        VlBcPis = VlBcPisNc
        VlBcPisTot = VlBcPisNcTot
    Else
        VlBcPisCumTot = 0
        VlBcPisNc = 0
        VlBcPis = 0
    End If
    VlBcPis = Round(VlBcPis, 2)
    VlBcPisTot = Round(VlBcPisTot, 2)
    '****************************************************************************************************************************
    If MNull(TblConsM105("BaseCred")) = "13" Then
        SQL = " SELECT Nome FROM LivSPedPisCofinsBaseCalc WHERE Codigo = '13'"   'CFOP 1922-2922
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        DescCred = TblCons("Nome")
    Else
        DescCred = ""
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM105 (" + Chr(13)
    SQL = SQL + " Registro     ," + Chr(13)
    SQL = SQL + " Empresa      ," + Chr(13)
    SQL = SQL + " Data         ," + Chr(13)
    SQL = SQL + " NatBcCred    ," + Chr(13)
    SQL = SQL + " CstPis       ," + Chr(13)
    SQL = SQL + " VlBcPisTot   ," + Chr(13)
    SQL = SQL + " VlBcPisCum   ," + Chr(13)
    SQL = SQL + " VlBcPisNc    ," + Chr(13)
    SQL = SQL + " VlBcPis      ," + Chr(13)
    SQL = SQL + " QuantBcPisTot," + Chr(13)
    SQL = SQL + " QuantBcPis   ," + Chr(13)
    SQL = SQL + " DescCred     )" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM105("BaseCred")) + "," + Chr(13)                   'NatBcCred
    SQL = SQL + MSqlStr(TblConsM105("CstPis")) + "," + Chr(13)                     'CstPis
    SQL = SQL + MSqlNum(TblConsM105("BasePisTot")) + "," + Chr(13)                 'VlBcPisTot
    SQL = SQL + MSqlNum(VlBcPisCumTot) + "," + Chr(13)                             'VlBcPisCum
    SQL = SQL + MSqlNum(VlBcPisNcTot) + "," + Chr(13)                              'VlBcPisNc
    SQL = SQL + MSqlNum(VlBcPis) + "," + Chr(13)                                   'VlBcPis
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcPisTot
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcPis
    SQL = SQL + MSqlStr(Left(DescCred, 60)) + ")" + Chr(13)                        'DescCred
    If TblConsM105("BaseCred") <> "" Then
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlBcPis) AS VlBcPis FROM LivSpedPisCofinsM105" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlBcPis = MVal(TblCons("VlBcPis"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If VlBcPis >= 0 Then
        SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
        SQL = SQL + " VlBcPis =  " + MSqlNum(VlBcPis) + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        SQL = " DELETE LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Return
End Sub
Private Sub Registro_M500()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M500 ****************************************************************
    '****************************************************************************************************************************
    Dim IndCodCredito As String
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M500 "
    LblMns.Caption = "M500-Credito de Cofins": DoEvents
    TotVlCred = 0
    TotVlCredDeb = 0
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM505" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT TO_NUMBER(MAX(Registro)) + 1 AS Registro FROM LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = EmpConsolidado + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M500 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
    SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
    SQL = SQL + " A.AliqCofins AS AliqCofins," + Chr(13)
    SQL = SQL + " DECODE(C.CodCred,'101',ROUND(SUM(A.BaseCofins * " + MSqlNum(Fator101) + "),2),SUM(A.BaseCofins) - ROUND(SUM(A.BaseCofins * " + MSqlNum(Fator101) + "),2)) AS BaseCofins," + Chr(13)
    SQL = SQL + " DECODE(C.CodCred,'101',ROUND(SUM(A.Cofins * " + MSqlNum(Fator101) + "),2),SUM(A.Cofins) - ROUND(SUM(A.Cofins * " + MSqlNum(Fator101) + "),2)) AS Cofins" + Chr(13)
    SQL = SQL + " FROM  " + TabLivSpedPisCofinsApur + " A," + Chr(13)
    SQL = SQL + "       LivSpedPisCofinsClasCred C" + Chr(13)
    SQL = SQL + " WHERE A.CstCofins=C.Cst" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.AliqCofins=C.Aliquota" + Chr(13)
    SQL = SQL + " AND   A.CstCofins BETWEEN '50' AND '66'" + Chr(13)
    SQL = SQL + " AND   A.AliqCofins > 0" + Chr(13)
    SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   A.Origem NOT IN ('C120')" + Chr(13)
    SQL = SQL + " AND   NOT EXISTS (SELECT 1 FROM  " + TabLivSpedPisCofinsApur + " LV" + Chr(13)
    SQL = SQL + "                   WHERE LV.ORIGEM = 'C120'" + Chr(13)
    SQL = SQL + "                   AND   LV. Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + "                   AND   LV.RegFiscal = A.RegFiscal" + Chr(13)
    SQL = SQL + "                   AND   LV.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " AND   C.CodCred NOT IN ('108','208','308')" + Chr(13)
    SQL = SQL + " GROUP BY DECODE(A.Origem,'F800','1','0')," + Chr(13)
    SQL = SQL + " C.CodCred," + Chr(13)
    SQL = SQL + " A.AliqCofins" + Chr(13)
    SQL = SQL + " UNION ALL" + Chr(13)
    SQL = SQL + " SELECT DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
    SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
    SQL = SQL + " A.AliqCofins AS AliqCofins," + Chr(13)
    SQL = SQL + " DECODE(C.CodCred,'101',ROUND(SUM(A.BaseCofins * " + MSqlNum(Fator101) + "),2),SUM(A.BaseCofins) - ROUND(SUM(A.BaseCofins * " + MSqlNum(Fator101) + "),2)) AS BaseCofins," + Chr(13)
    SQL = SQL + " DECODE(C.CodCred,'101',ROUND(SUM(A.Cofins * " + MSqlNum(Fator101) + "),2),SUM(A.Cofins) - ROUND(SUM(A.Cofins * " + MSqlNum(Fator101) + "),2)) AS Cofins" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
    SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
    SQL = SQL + " WHERE A.CstCofins = C.Cst" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.AliqCofins=C.Aliquota" + Chr(13)
    SQL = SQL + " AND   A.CstCofins BETWEEN '50' AND '66'" + Chr(13)
    SQL = SQL + " AND   A.AliqCofins > 0" + Chr(13)
    SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   C.CodCred IN ('108','208','308')" + Chr(13)
    SQL = SQL + " AND   A.Origem IN ('C120')" + Chr(13)
    SQL = SQL + " GROUP BY DECODE(A.Origem,'F800','1','0')," + Chr(13)
    SQL = SQL + " C.CodCred," + Chr(13)
    SQL = SQL + " A.AliqCofins" + Chr(13)
    SQL = SQL + " ORDER BY IndCredOri," + Chr(13)
    SQL = SQL + " CodCred," + Chr(13)
    SQL = SQL + " AliqCofins" + Chr(13)
    Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM500.EOF) Then
        TblConsM500.MoveFirst
        While Not (TblConsM500.EOF)
            GoSub M500
            '********************************************************************************************************************
            '************************************* REGISTRO M505 ****************************************************************
            '********************************************************************************************************************
            SQL = " SELECT A.BaseCred AS BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
            SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
            SQL = SQL + " A.AliqCofins AS AliqCofins," + Chr(13)
            SQL = SQL + " A.CstCofins AS CstCofins," + Chr(13)
            SQL = SQL + " SUM(A.BaseCofins) AS BaseCofinsTot," + Chr(13)
            SQL = SQL + " ROUND(SUM(A.BaseCofins*A.AliqCofins/100),2) AS CofinsTot," + Chr(13)
            SQL = SQL + " CASE WHEN C.CodCred = '101'" + Chr(13)
            SQL = SQL + "      THEN ROUND(SUM(A.BaseCofins * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      ELSE SUM(A.BaseCofins) - ROUND(SUM(A.BaseCofins * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      END AS BaseCofins," + Chr(13)
            SQL = SQL + " CASE WHEN C.CodCred = '101'" + Chr(13)
            SQL = SQL + "      THEN ROUND(SUM(A.BaseCofins * A.AliqCofins / 100 * " + MSqlNum(Fator101) + "),2)"
            SQL = SQL + "      ELSE SUM(A.BaseCofins * A.AliqCofins / 100) - ROUND(SUM(A.BaseCofins * A.AliqCofins / 100 * " + MSqlNum(Fator101) + "),2)"
            SQL = SQL + "      END  AS Cofins" + Chr(13)
            SQL = SQL + " FROM  " + TabLivSpedPisCofinsApur + " A," + Chr(13)
            SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
            SQL = SQL + " WHERE A.CstCofins = C.Cst" + Chr(13)
            SQL = SQL + " AND   A.AliqCofins = C.Aliquota" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstCofins BETWEEN '50' AND '66'" + Chr(13)
            SQL = SQL + " AND   A.AliqCofins > 0" + Chr(13)
            SQL = SQL + " AND   DECODE(A.Origem,'F800','1','0') = '0'" + Chr(13)
            SQL = SQL + " AND   C.CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
            SQL = SQL + " AND   A.AliqCofins = " + MSqlNum(TblConsM500("AliqCofins")) + Chr(13)
            SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   C.CodCred NOT IN ('108','208','308')" + Chr(13)
            SQL = SQL + " AND   A.Origem NOT IN ('C120')" + Chr(13)
            SQL = SQL + " AND   NOT EXISTS (SELECT 1 FROM  " + TabLivSpedPisCofinsApur + " LV" + Chr(13)
            SQL = SQL + "                   WHERE LV.ORIGEM = 'C120'" + Chr(13)
            SQL = SQL + "                   AND   LV.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + "                   AND   LV.RegFiscal = A.RegFiscal " + Chr(13)
            SQL = SQL + "                   AND   LV.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + "                  )" + Chr(13)
            SQL = SQL + " GROUP BY A.BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0')," + Chr(13)
            SQL = SQL + " C.CodCred," + Chr(13)
            SQL = SQL + " A.AliqCofins," + Chr(13)
            SQL = SQL + " A.CstCofins" + Chr(13)
            SQL = SQL + " UNION ALL" + Chr(13)
            SQL = SQL + " SELECT NVL(A.BaseCred,'00') AS BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
            SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
            SQL = SQL + " A.AliqCofins AS AliqCofins," + Chr(13)
            SQL = SQL + " A.CstCofins AS CstCofins," + Chr(13)
            SQL = SQL + " SUM(A.BaseCofins) AS BaseCofinsTot," + Chr(13)
            SQL = SQL + " ROUND(SUM(A.BaseCofins*A.AliqCofins/100),2) AS CofinsTot," + Chr(13)
            SQL = SQL + " CASE WHEN C.CodCred = '101'" + Chr(13)
            SQL = SQL + "      THEN ROUND(SUM(A.BaseCofins * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      ELSE SUM(A.BaseCofins) - ROUND(SUM(A.BaseCofins * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      END AS BaseCofins," + Chr(13)
            SQL = SQL + " CASE WHEN C.CodCred = '101'" + Chr(13)
            SQL = SQL + "      THEN ROUND(SUM(A.BaseCofins * A.AliqCofins / 100 * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      ELSE SUM(A.BaseCofins * A.AliqCofins / 100) - ROUND(SUM(A.BaseCofins * A.AliqCofins / 100 * " + MSqlNum(Fator101) + "),2)" + Chr(13)
            SQL = SQL + "      END  AS Cofins" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
            SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
            SQL = SQL + " WHERE A.CstCofins = C.Cst" + Chr(13)
            SQL = SQL + " AND   A.AliqCofins = C.Aliquota" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstCofins BETWEEN '50' AND '66'" + Chr(13)
            SQL = SQL + " AND   A.AliqCofins > 0" + Chr(13)
            SQL = SQL + " AND   DECODE(A.Origem,'F800','1','0') = '0'" + Chr(13)
            SQL = SQL + " AND   C.CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
            SQL = SQL + " AND   A.AliqCofins = " + MSqlNum(TblConsM500("AliqCofins")) + Chr(13)
            SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   C.CodCred in ('108','208','308')" + Chr(13)
            SQL = SQL + " AND   A.Origem in ('C120') " + Chr(13)
            SQL = SQL + " GROUP BY A.BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0')," + Chr(13)
            SQL = SQL + " C.CodCred," + Chr(13)
            SQL = SQL + " A.AliqCofins," + Chr(13)
            SQL = SQL + " A.CstCofins" + Chr(13)
            SQL = SQL + " ORDER BY BaseCred," + Chr(13)
            SQL = SQL + " IndCredOri," + Chr(13)
            SQL = SQL + " CodCred," + Chr(13)
            SQL = SQL + " AliqCofins," + Chr(13)
            SQL = SQL + " CstCofins" + Chr(13)
            Set TblConsM505 = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblConsM505.EOF) Then
                TblConsM505.MoveFirst
                While Not (TblConsM505.EOF)
                    GoSub M505
                    TblConsM505.MoveNext
                Wend
            End If
            Set TblConsM505 = Nothing
            '********************************************************************************************************************
            TblConsM500.MoveNext
        Wend
    End If
    Set TblConsM500 = Nothing
    Exit Sub
M500:
    '****************************************************************************************************************************
    Registro = PFormat(Registro + 1, "##########")
    '****************************************************************************************************************************
    VlBcCofins = TblConsM500("BaseCofins")
    VlCred = VlBcCofins * TblConsM500("AliqCofins") / 100
    '****************************************************************************************************************************
    TotVlCred = TotVlCred + VlCred
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlrCredCofins) AS Total FROM LivSpedPisCofinsF800" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF800 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    VlCred = VlCred + MVal(TotalF800)
    TotVlCred = TotVlCred + MVal(TotalF800)
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM500 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " CodCred," + Chr(13)
    SQL = SQL + " IndCredOri," + Chr(13)
    SQL = SQL + " VlBcCofins," + Chr(13)
    SQL = SQL + " AliqCofins," + Chr(13)
    SQL = SQL + " QuantBcCofins," + Chr(13)
    SQL = SQL + " AliqCofinsQuant," + Chr(13)
    SQL = SQL + " VlCred," + Chr(13)
    SQL = SQL + " VlAjusAcres," + Chr(13)
    SQL = SQL + " VlAjusReduc," + Chr(13)
    SQL = SQL + " VlCredDif," + Chr(13)
    SQL = SQL + " VlCredDisp," + Chr(13)
    SQL = SQL + " IndDescCred," + Chr(13)
    SQL = SQL + " VlCredDesc," + Chr(13)
    SQL = SQL + " SldCred )" + Chr(13)
    SQL = SQL + " VALUES (" + Chr(13)
    If Indicador = "0" Then
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
        SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
        SQL = SQL + MSqlStr(TblConsM500("CodCred")) + "," + Chr(13)                    'CodCred
        SQL = SQL + MSqlStr(TblConsM500("IndCredOri")) + "," + Chr(13)                 'IndCredOri
        SQL = SQL + MSqlNum(VlBcCofins) + "," + Chr(13)                                'VlBcCofins
        SQL = SQL + MSqlNum(TblConsM500("AliqCofins")) + "," + Chr(13)                 'AliqCofins
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcCofins
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'AliqCofinsQuant
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCred
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusAcres
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusReduc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlCredDif
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCredDisp
        SQL = SQL + MSqlStr(Indicador) + "," + Chr(13)                                 'IndDescCred
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCredDesc
        SQL = SQL + MSqlNum(0) + ")" + Chr(13)                                         'SldCred
    Else
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
        SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
        SQL = SQL + MSqlStr(TblConsM500("CodCred")) + "," + Chr(13)                    'CodCred
        SQL = SQL + MSqlStr(TblConsM500("IndCredOri")) + "," + Chr(13)                 'IndCredOri
        SQL = SQL + MSqlNum(VlBcCofins) + "," + Chr(13)                                'VlBcCofins
        SQL = SQL + MSqlNum(TblConsM500("AliqCofins")) + "," + Chr(13)                 'AliqCofins
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcCofins
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'AliqCofinsQuant
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCred
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusAcres
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusReduc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlCredDif
        SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                    'VlCredDisp
        If TblConsM500("CodCred") = "101" Then
           If VlrDebitoCofins101 - VlCred > 0 Then
                IndCodCredito = "0"
                SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)                     'IndDescCred
                SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                            'VlCredDesc
                Saldo = 0
                VlrDebitoCofins101 = VlrDebitoCofins101 - VlCred
                TotVlCredDeb = TotVlCredDeb + VlCred
           Else
                IndCodCredito = Indicador
                SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)                      'IndDescCred
                SQL = SQL + MSqlNum(VlrDebitoCofins101) + "," + Chr(13)                 'VlCredDesc
                Saldo = VlCred - VlrDebitoCofins101
                If VlrDebitoCofins101 <> 0 Then
                    TotVlCredDeb = TotVlCredDeb + VlrDebitoCofins101
                End If
                VlrDebitoCofins101 = 0
           End If
        End If
        If TblConsM500("CodCred") = "201" Then
           If VlrDebitoCofins201 - VlCred > 0 Then
                IndCodCredito = "0"
                SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)                     'IndDescCred
                SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                            'VlCredDesc
                Saldo = 0
                VlrDebitoCofins201 = VlrDebitoCofins201 - VlCred
                TotVlCredDeb = TotVlCredDeb + VlCred
           Else
                IndCodCredito = Indicador
                SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)                      'IndDescCred
                SQL = SQL + MSqlNum(VlrDebitoCofins201) + "," + Chr(13)                 'VlCredDesc
                Saldo = VlCred - VlrDebitoCofins201
                If VlrDebitoCofins201 <> 0 Then
                    TotVlCredDeb = TotVlCredDeb + VlrDebitoCofins201
                End If
                VlrDebitoCofins201 = 0
           End If
        End If
        SQL = SQL + MSqlNum(Saldo) + ")" + Chr(13)                                     'SldCred
    End If
    AbreTabela.SqlSELECT (SQL)
    Return
M505:
    '****************************************************************************************************************************
    If Total <> 0 Or VlCred <> 0 Then
        VlBcCofinsCum = Round(MVal(TblConsM505("BaseCofins")) * FatorCum, 2)
        VlBcCofinsCumTot = Round(MVal(TblConsM505("BaseCofinsTot")) * FatorCum, 2)
        VlBcCofinsNc = MVal(TblConsM505("BaseCofins")) - VlBcCofinsCum
        VlBcCofinsNcTot = MVal(TblConsM505("BaseCofinsTot")) - VlBcCofinsCumTot
        '************************************************************************************************************************
        VlBcCofins = VlBcCofinsNc
        VlBcCofinsTot = VlBcCofinsNcTot
    Else
        VlBcCofinsCumTot = 0
        VlBcCofinsNc = 0
        VlBcCofins = 0
    End If
    VlBcCofins = Round(VlBcCofins, 2)
    VlBcCofinsTot = Round(VlBcCofinsTot, 2)
    '****************************************************************************************************************************
    If MNull(TblConsM505("BaseCred")) = "13" Then
        SQL = " SELECT Nome FROM LivSPedPisCofinsBaseCalc WHERE Codigo = '13'"   'CFOP 1922-2922
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        DescCred = TblCons("Nome")
    Else
        DescCred = ""
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM505 (" + Chr(13)
    SQL = SQL + " Registro     ," + Chr(13)
    SQL = SQL + " Empresa      ," + Chr(13)
    SQL = SQL + " Data         ," + Chr(13)
    SQL = SQL + " NatBcCred    ," + Chr(13)
    SQL = SQL + " CstCofins       ," + Chr(13)
    SQL = SQL + " VlBcCofinsTot   ," + Chr(13)
    SQL = SQL + " VlBcCofinsCum   ," + Chr(13)
    SQL = SQL + " VlBcCofinsNc    ," + Chr(13)
    SQL = SQL + " VlBcCofins      ," + Chr(13)
    SQL = SQL + " QuantBcCofinsTot," + Chr(13)
    SQL = SQL + " QuantBcCofins   ," + Chr(13)
    SQL = SQL + " DescCred     )" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM505("BaseCred")) + "," + Chr(13)                   'NatBcCred
    SQL = SQL + MSqlStr(TblConsM505("CstCofins")) + "," + Chr(13)                  'CstCofins
    SQL = SQL + MSqlNum(TblConsM505("BaseCofinsTot")) + "," + Chr(13)              'VlBcCofinsTot
    SQL = SQL + MSqlNum(VlBcCofinsCumTot) + "," + Chr(13)                          'VlBcCofinsCum
    SQL = SQL + MSqlNum(VlBcCofinsNcTot) + "," + Chr(13)                           'VlBcCofinsNc
    SQL = SQL + MSqlNum(VlBcCofins) + "," + Chr(13)                                'VlBcCofins
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcCofinsTot
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcCofins
    SQL = SQL + MSqlStr(Left(DescCred, 60)) + ")" + Chr(13)                        'DescCred
    If TblConsM505("BaseCred") <> "" Then
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlBcCofins) AS VlBcCofins FROM LivSpedPisCofinsM505" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlBcCofins = MVal(TblCons("VlBcCofins"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If VlBcCofins >= 0 Then
        SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
        SQL = SQL + " VlBcCofins =  " + MSqlNum(VlBcCofins) + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        SQL = " DELETE LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Return
End Sub
Private Sub Registro_M200()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M200 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M200 "
    LblMns.Caption = "M200-Debito de PisPasep": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM210" + Chr(13)
    SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  TO_NUMBER(MAX(Registro))+1 AS Registro FROM   LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + " WHERE  SUBSTR(Registro,1,2)=" + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = EmpConsolidado + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M200 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM(PIS) AS PIS FROM   (" + Chr(13)
    If CalculoExato = False Then
        SQL = SQL + " SELECT AliqPis,ROUND(SUM(BasePis*AliqPis/100),2) AS Pis" + Chr(13)
    Else
        SQL = SQL + " SELECT SUM(Pis) AS Pis" + Chr(13)
    End If
    SQL = SQL + " FROM   " + TabLivSpedPisCofinsApur + Chr(13)
    SQL = SQL + " WHERE  CstPis BETWEEN '01' AND    '05'" + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCont IN ('01','02','03','04','31','32','51','71')" + Chr(13)
    SQL = SQL + " AND    AliqPis>0" + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " GROUP BY AliqPis" + Chr(13)
    SQL = SQL + " ORDER BY AliqPis) A" + Chr(13)
    Set TblConsM200 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM200.EOF) Then
        TblConsM200.MoveFirst
        '************************************************************************************************************************
        TotVlCredBase = 0
        TotCredDescAnt = 0
        '************************************************************************************************************************
        SQL = " SELECT SUM(NVL(VlCredDescEfd,0)-NVL(SdCredDispefd,0)) AS VlCredBase,SUM(VlCredDescEfd) AS VlCredDescEfd,SUM(VlSaldoAnterior) AS VlSaldoAnterior" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
        TotVlCredBase = MVal(TblCons1100("VlCredBase"))
        If TotVlCredBase < 0 Then TotVlCred = 0
        TotCredDescAnt = MVal(TblCons1100("VlCredDescEfd"))
        Set TblCons1100 = Nothing
        '************************************************************************************************************************
        DifApTot = MVal(MVal(TblConsM200("Pis"))) - TotVlCred - TotVlCredBase
        If DifApTot < 0 Then
            SQL = " SELECT ROWID,VlCredDescEfd FROM   LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " ORDER BY VlCredDescEfd DESC" + Chr(13)
            Set TblConsDif1100 = AbreTabela.SqlSELECT(SQL)
            ROWID = TblConsDif1100("ROWID")
            Set TblConsDif1100 = Nothing
            '********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " VlCredDescEfd=VlCredDescEfd+" + MSqlNum(DifApTot) + "," + Chr(13)
            SQL = SQL + " SldCredFim=SldCredFim-" + MSqlNum(DifApTot) + "," + Chr(13)
            SQL = SQL + " VlSaldo=VlSaldo-" + MSqlNum(DifApTot) + Chr(13)
            SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TotCredDescAnt = TotCredDescAnt + DifApTot
            '********************************************************************************************************************
        Else
'********************************************************************************************************************
' QUICKACCESS AJUSTE
'********************************************************************************************************************
If TotCredDescAnt = 0 Then
    DifPis101 = Round(MVal(TblConsM200("Pis")) * Fator101, 2)
    DifPis201 = MVal(TblConsM200("Pis")) - DifPis101
Else
    DifPis101 = Round(TotCredDescAnt * Fator101, 2)
    DifPis201 = TotCredDescAnt - DifPis101
End If
'********************************************************************************************************************
SQL = " SELECT ROWID,VlCredDescEfd FROM   LivSpedPisCofins1100" + Chr(13)
SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
SQL = SQL + " ORDER BY VlCredDescEfd DESC" + Chr(13)
Set TblConsDif1100 = AbreTabela.SqlSELECT(SQL)
If Not (TblConsDif1100.EOF) Then
    ROWID = TblConsDif1100("ROWID")
    '********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd=" + MSqlNum(DifPis101) + Chr(13)
    SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
End If
Set TblConsDif1100 = Nothing
'*****************************************************************************************************************************
'********************************************************************************************************************
SQL = " SELECT ROWID,VlCredDescEfd FROM   LivSpedPisCofins1100" + Chr(13)
SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
SQL = SQL + " ORDER BY VlCredDescEfd DESC" + Chr(13)
Set TblConsDif1100 = AbreTabela.SqlSELECT(SQL)
If Not (TblConsDif1100.EOF) Then
    ROWID = TblConsDif1100("ROWID")
    '********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd=" + MSqlNum(DifPis201) + Chr(13)
    SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
End If
Set TblConsDif1100 = Nothing
'*****************************************************************************************************************************
'********************************************************************************************************************
        End If
        '************************************************************************************************************************
        While Not (TblConsM200.EOF)
            GoSub M200
            '********************************************************************************************************************
            '************************************* REGISTRO M210 ****************************************************************
            '********************************************************************************************************************
            If CalculoExato = False Then
                SQL = " SELECT CodCont,AliqPis,SUM(BasePis) AS BasePis,ROUND(SUM(BasePis*AliqPis/100),2) AS Pis,SUM(Total) AS Total" + Chr(13)
            Else
                SQL = " SELECT CodCont,AliqPis,SUM(BasePis) AS BasePis,SUM(Pis) AS Pis,SUM(Total) AS Total" + Chr(13)
            End If
            SQL = SQL + " FROM   " + TabLivSpedPisCofinsApur + Chr(13)
            SQL = SQL + " WHERE  CstPis BETWEEN '01' AND    '05'" + Chr(13)
            SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND    CodCont IN ('01','02','03','04','31','32','51','71')" + Chr(13)
            SQL = SQL + " AND    AliqPis>0" + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " GROUP BY CodCont,AliqPis" + Chr(13)
            SQL = SQL + " ORDER BY CodCont,AliqPis" + Chr(13)
            Set TblConsM210 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM210.EOF) Then
                TblConsM210.MoveFirst
                While Not (TblConsM210.EOF)
                    GoSub M210
                    TblConsM210.MoveNext
                Wend
            End If
            Set TblConsM210 = Nothing
            TblConsM200.MoveNext
        Wend
    End If
    Set TblConsM200 = Nothing
    Exit Sub
M200:
    '****************************************************************************************************************************
    If Presumido = False Then
        '************************************************************************************************************************
       'VlrSdo=mval(TblConsM200("Pis"))-TotVlCred-TotCredDescAnt
       'VlrSdo101=Round(VlrSdo*Fator101,2)
       'VlrSdo201=VlrSdo-VlrSdo101
        '************************************************************************************************************************
       'If VlrSdo101<0 Then
        '************************************************************************************************************************
       '    SQL=" SELECT Registro FROM   LivSpedPisCofins1100"+Chr(13)
       '    SQL=SQL+" WHERE  Data BETWEEN "+MsqlDat(DataInicio)+" AND    "+MsqlDat(DataTermino)+Chr(13)
       '    SQL=SQL+" AND    Empresa="+MSqlStr(EmpConsolidado)+Chr(13)
       '    SQL=SQL+" AND    CodCred="+MSqlStr("101")+Chr(13)
       '    SQL=SQL+" ORDER BY VlCredDescEfd DESC"+Chr(13)
       '    Set TblCons200Aj=AbreTabela.SqlSELECT(SQL)
       '    Registro=TblCons200Aj("Registro")
       '    Set TblCons200Aj=Nothing
        '************************************************************************************************************************
       '    SQL="UPDATE LivSpedPisCofins1100 SET"+Chr(13)
       '    SQL=SQL+" VlCredDescEfd=VlCredDescEfd+"+MSqlNum(VlrSdo101)+Chr(13)
       '    SQL=SQL+" WHERE  Registro="+MSqlStr(Registro)
       '    AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       '    SQL="UPDATE LivSpedPisCofins1100 SET"+Chr(13)
       '    SQL=SQL+" SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout"+Chr(13)
       '    SQL=SQL+" WHERE  Registro="+MSqlStr(Registro)
       '    AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       '    TotCredDescAnt=TotCredDescAnt+VlrSdo101
        '************************************************************************************************************************
       'End If
        '************************************************************************************************************************
       'If VlrSdo201<0 Then
        '************************************************************************************************************************
       '    SQL=" SELECT Registro FROM   LivSpedPisCofins1100"+Chr(13)
       '    SQL=SQL+" WHERE  Data BETWEEN "+MsqlDat(DataInicio)+" AND    "+MsqlDat(DataTermino)+Chr(13)
       '    SQL=SQL+" AND    Empresa="+MSqlStr(EmpConsolidado)+Chr(13)
       '    SQL=SQL+" AND    CodCred="+MSqlStr("201")+Chr(13)
       '    SQL=SQL+" ORDER BY VlCredDescEfd DESC"+Chr(13)
       '    Set TblCons200Aj=AbreTabela.SqlSELECT(SQL)
       '    Registro=TblCons200Aj("Registro")
       '    Set TblCons200Aj=Nothing
        '************************************************************************************************************************
       '    SQL="UPDATE LivSpedPisCofins1100 SET"+Chr(13)
       '    SQL=SQL+" VlCredDescEfd=VlCredDescEfd+"+MSqlNum(VlrSdo201)+Chr(13)
       '    SQL=SQL+" WHERE  Registro="+MSqlStr(Registro)
       '    AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       '    SQL="UPDATE LivSpedPisCofins1100 SET"+Chr(13)
       '    SQL=SQL+" SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout"+Chr(13)
       '    SQL=SQL+" WHERE  Registro="+MSqlStr(Registro)
       '    AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       '    TotCredDescAnt=TotCredDescAnt+VlrSdo201
        '************************************************************************************************************************
       'End If
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = " SELECT TO_NUMBER(NVL(MAX(Registro),'0'))+1 AS Registro FROM   LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + " WHERE  SUBSTR(Registro,1,2)=" + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = EmpConsolidado + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM200 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " VlTotContNcper," + Chr(13)
    SQL = SQL + " VlTotCredDesc," + Chr(13)
    SQL = SQL + " VlTotCredDescAnt," + Chr(13)
    SQL = SQL + " VlTotContNcDev," + Chr(13)
    SQL = SQL + " VlRetNc," + Chr(13)
    SQL = SQL + " VlOutDedNc," + Chr(13)
    SQL = SQL + " VlContNcRec," + Chr(13)
    SQL = SQL + " VlTotContCumPer," + Chr(13)
    SQL = SQL + " VlRetCum," + Chr(13)
    SQL = SQL + " VlOutDedCum," + Chr(13)
    SQL = SQL + " VlContCumRec," + Chr(13)
    SQL = SQL + " VlTotContRec)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                           'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                     'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                 'Data
    If Presumido = False Then
        SQL = SQL + MSqlNum(MVal(TblConsM200("Pis"))) + "," + Chr(13)             'VlTotContNcper
    Else
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
    End If
    If Indicador = "0" Then
        SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                      'VlTotCredDesc
        SQL = SQL + MSqlNum(TotCredDescAnt) + "," + Chr(13)                 'VlTotCredDescAnt
        If Presumido = False Then
            SQL = SQL + MSqlNum(MVal(TblConsM200("Pis")) - TotVlCred - TotCredDescAnt) + "," + Chr(13) 'VlTotContNcDev
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlRetNc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlOutDedNc
        If Presumido = False Then
            SQL = SQL + MSqlNum(MVal(TblConsM200("Pis")) - TotVlCred - TotCredDescAnt - 0 - 0) + "," + Chr(13) 'VlContNcCred
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
        End If
        If Presumido = False Then
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                         'VlTotContCumPer
        Else
            SQL = SQL + MSqlNum(MVal(TblConsM200("Pis"))) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlRetCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlOutDedCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlContCumRec
        SQL = SQL + MSqlNum(MVal(TblConsM200("Pis")) - TotVlCred - TotCredDescAnt - 0 - 0) + ")" 'VlTotContRec + Chr(13)
    Else
        If TotVlCredDeb > 0 Then
            If MVal(TblConsM200("Pis")) - TotVlCredDeb - TotCredDescAnt < 0 Then
                TotCredDescAnt = 0
            End If
            SQL = SQL + MSqlNum(TotVlCredDeb) + "," + Chr(13)               'VlTotCredDesc
            SQL = SQL + MSqlNum(TotCredDescAnt) + "," + Chr(13)             'VlTotCredDescAnt
            If Presumido = False Then
                If MVal(TblConsM200("Pis")) - TotVlCredDeb - TotCredDescAnt < 0 Then
                    SQL = SQL + MSqlNum(0) + "," + Chr(13)                  'VlTotContNcDev
                Else
                    SQL = SQL + MSqlNum(MVal(TblConsM200("Pis")) - TotVlCredDeb - TotCredDescAnt) + "," + Chr(13)
                End If
            Else
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                  'VlTotCredDesc
            SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                  'VlTotCredDescAnt
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                          'VlTotContNcDev
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlRetNc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlOutDedNc
        If TotVlCredDeb > 0 Then
            If Presumido = False Then
                SQL = SQL + MSqlNum(MVal(TblConsM200("Pis")) - TotVlCredDeb - TotCredDescAnt - 0 - 0) + "," + Chr(13) 'VlContNcRec
            Else
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                          'VlContNcRec
        End If
        If Presumido = False Then
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                          'VlTotContCumPer
        Else
            SQL = SQL + MSqlNum(MVal(TblConsM200("Pis"))) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlRetCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlOutDedCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlContCumRec
        SQL = SQL + MSqlNum(0) + ")" + Chr(13)                              'VlTotContRec
    End If
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    '************************************* AJUSTE M200 ******************************************************************
    '********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlTOTCredDesc = VlTOTCredDesc + VlTotContNcDev ," + Chr(13)
    SQL = SQL + " VlTotContNcDev = 0" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   ABS(VlTotContNcDev) = " + MSqlNum(0.01) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlRDedPis) AS Total" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND   IndNatDed='0'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF700 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    If TotalF700 <> 0 Then
        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
        SQL = SQL + " VlOutDedNc=" + MSqlNum(TotalF700) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlRDedPis) AS Total" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND   IndNatDed='1'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF700 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    If TotalF700 <> 0 Then
        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
        SQL = SQL + " VlOutDedCum=" + MSqlNum(TotalF700) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If AjustarOutrosDebitos = False Then
        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
        SQL = SQL + " VlContNcRec=VlTotContNcDev-VlRetNc-VlOutDedNc " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
        SQL = SQL + " VlContCumRec=VlTotContCumPer-VlRetCum-VlOutDedCum " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
        SQL = SQL + " VlTotContRec=VlContNcRec+VlContCumRec " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT Registro,VlTotContNcdev" + Chr(13)
    SQL = SQL + " FROM  LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Registro = TblCons("Registro")
        VlTotContNcDev = MVal(TblCons("VlTotContNcdev"))
        Set TblCons = Nothing
        If VlTotContNcDev < 0 Then
            SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
            SQL = SQL + " VlTotContNcdev=VlTotContNcdev+" + MSqlNum(Abs(VlTotContNcDev)) + "," + Chr(13)
            SQL = SQL + " VlContNcRec=VlContNcRec+" + MSqlNum(Abs(VlTotContNcDev)) + "," + Chr(13)
            SQL = SQL + " VlTotContRec=VlTotContRec+" + MSqlNum(Abs(VlTotContNcDev)) + "," + Chr(13)
            SQL = SQL + " VlTOTCredDesc=VlTOTCredDesc-" + MSqlNum(Abs(VlTotContNcDev)) + " " + Chr(13)
            SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Return
M210:
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM210 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " CodCont," + Chr(13)
    SQL = SQL + " VlRecBrt," + Chr(13)
    SQL = SQL + " VlBcCont," + Chr(13)
    SQL = SQL + " AliqPis," + Chr(13)
    SQL = SQL + " QuantBcPis," + Chr(13)
    SQL = SQL + " AliqPisQuant," + Chr(13)
    SQL = SQL + " VlContApur," + Chr(13)
    SQL = SQL + " VlAjusAcres," + Chr(13)
    SQL = SQL + " VlAjusReduc," + Chr(13)
    SQL = SQL + " VlContDifer," + Chr(13)
    SQL = SQL + " VlContDiferAnt," + Chr(13)
    SQL = SQL + " VlContPer)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                          'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                    'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                'Data
    SQL = SQL + MSqlStr(TblConsM210("CodCont")) + "," + Chr(13)            'CodCont
    SQL = SQL + MSqlNum(TblConsM210("Total")) + "," + Chr(13)              'VlRecBrt
    SQL = SQL + MSqlNum(TblConsM210("BasePis")) + "," + Chr(13)            'VlBcCont
    SQL = SQL + MSqlNum(TblConsM210("AliqPis")) + "," + Chr(13)            'AliqPis
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'QuantBcPis
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'AliqPisQuant
    SQL = SQL + MSqlNum(TblConsM210("Pis")) + "," + Chr(13)                'VlContApur
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'VlAjusAcres
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'VlAjusReduc
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'VlContDifer
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'VlContDiferAnt
    SQL = SQL + MSqlNum(TblConsM210("Pis")) + ")" + Chr(13)                'VlContPer
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM210 SET" + Chr(13)
    SQL = SQL + " VlBContAjus = NVL (VlBcCont,0)  + NVL (VlAjusAcres,0) -NVL (VlAjusReducBcPis,0)" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    Return
End Sub
Private Sub Registro_M600()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M600 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M600 "
    LblMns.Caption = "M600-Debito de CofinsPasep": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM610" + Chr(13)
    SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT TO_NUMBER(NVL(MAX(Registro),'0'))+1 AS Registro FROM   LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE  SUBSTR(Registro,1,2)=" + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = EmpConsolidado + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M600 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM(COFINS) AS COFINS FROM   (" + Chr(13)
    If CalculoExato = False Then
        SQL = SQL + " SELECT ALIQCOFINS,ROUND(SUM(BaseCofins*AliqCofins/100),2) AS Cofins" + Chr(13)
    Else
        SQL = SQL + " SELECT SUM(Cofins) AS Cofins" + Chr(13)
    End If
    SQL = SQL + " FROM   " + TabLivSpedPisCofinsApur + Chr(13)
    SQL = SQL + " WHERE  CstCofins BETWEEN '01' AND    '05'" + Chr(13)
    SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND    CodCont IN ('01','02','03','04','31','32','51','71')" + Chr(13)
    SQL = SQL + " AND    AliqCofins>0" + Chr(13)
    SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " GROUP BY AliqCofins" + Chr(13)
    SQL = SQL + " ORDER BY AliqCofins) A" + Chr(13)
    Set TblConsM600 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM600.EOF) Then
        TblConsM600.MoveFirst
        '************************************************************************************************************************
        TotVlCredBase = 0
        TotCredDescAnt = 0
        '************************************************************************************************************************
        SQL = " SELECT SUM(NVL(VlCredDescEfd,0)-NVL(SdCredDispefd,0)) AS VlCredBase,SUM(VlCredDescEfd) AS VlCredDescEfd,SUM(VlSaldoAnterior) AS VlSaldoAnterior" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
        SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
        TotVlCredBase = MVal(TblCons1500("VlCredBase"))
        If TotVlCredBase < 0 Then TotVlCred = 0
        TotCredDescAnt = MVal(TblCons1500("VlCredDescEfd"))
        Set TblCons1500 = Nothing
        '************************************************************************************************************************
        DifApTot = MVal(TblConsM600("Cofins")) - TotVlCred - TotVlCredBase
        If DifApTot < 0 Then
            SQL = " SELECT ROWID,VlCredDescEfd FROM   LivSpedPisCofins1500" + Chr(13)
            SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " ORDER BY VlCredDescEfd DESC" + Chr(13)
            Set TblConsDif1500 = AbreTabela.SqlSELECT(SQL)
            ROWID = TblConsDif1500("ROWID")
            Set TblConsDif1500 = Nothing
            '********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
            SQL = SQL + " VlCredDescEfd=VlCredDescEfd+" + MSqlNum(DifApTot) + "," + Chr(13)
            SQL = SQL + " SldCredFim=SldCredFim-" + MSqlNum(DifApTot) + "," + Chr(13)
            SQL = SQL + " VlSaldo=VlSaldo-" + MSqlNum(DifApTot) + Chr(13)
            SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TotCredDescAnt = TotCredDescAnt + DifApTot
            '********************************************************************************************************************
        Else
'********************************************************************************************************************
' QUICKACCESS AJUSTE
'********************************************************************************************************************
If TotCredDescAnt = 0 Then
    DifCofins101 = Round(MVal(TblConsM600("Cofins")) * Fator101, 2)
    DifCofins201 = MVal(TblConsM600("Cofins")) - DifCofins101
Else
    DifCofins101 = Round(TotCredDescAnt * Fator101, 2)
    DifCofins201 = TotCredDescAnt - DifPis101
End If
'********************************************************************************************************************
SQL = " SELECT ROWID,VlCredDescEfd FROM   LivSpedPisCofins1500" + Chr(13)
SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
SQL = SQL + " AND    CodCred=" + MSqlStr("101") + Chr(13)
SQL = SQL + " ORDER BY VlCredDescEfd DESC" + Chr(13)
Set TblConsDif1500 = AbreTabela.SqlSELECT(SQL)
If Not (TblConsDif1500.EOF) Then
    ROWID = TblConsDif1500("ROWID")
    '********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd=" + MSqlNum(DifCofins101) + Chr(13)
    SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
End If
Set TblConsDif1500 = Nothing
'********************************************************************************************************************
'********************************************************************************************************************
SQL = " SELECT ROWID,VlCredDescEfd FROM   LivSpedPisCofins1500" + Chr(13)
SQL = SQL + " WHERE  Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
SQL = SQL + " AND    CodCred=" + MSqlStr("201") + Chr(13)
SQL = SQL + " ORDER BY VlCredDescEfd DESC" + Chr(13)
Set TblConsDif1500 = AbreTabela.SqlSELECT(SQL)
If Not (TblConsDif1500.EOF) Then
    ROWID = TblConsDif1500("ROWID")
    '********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd=" + MSqlNum(DifCofins201) + Chr(13)
    SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
    SQL = SQL + " WHERE  ROWID=" + MSqlStr(ROWID) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
End If
Set TblConsDif1500 = Nothing
'********************************************************************************************************************
'********************************************************************************************************************
Set TblConsDif1500 = Nothing
        End If
        '************************************************************************************************************************
        While Not (TblConsM600.EOF)
            '********************************************************************************************************************
            GoSub M600
            '********************************************************************************************************************
            '********************************************************************************************************************
            '************************************* REGISTRO M610 ****************************************************************
            '********************************************************************************************************************
            If CalculoExato = False Then
                SQL = " SELECT CodCont,AliqCofins,SUM(BaseCofins) AS BaseCofins,ROUND(SUM(BaseCofins*AliqCofins/100),2) AS Cofins,SUM(Total) AS Total" + Chr(13)
            Else
                SQL = " SELECT CodCont,AliqCofins,SUM(BaseCofins) AS BaseCofins,SUM(Cofins) AS Cofins,SUM(Total) AS Total" + Chr(13)
            End If
            SQL = SQL + " FROM   " + TabLivSpedPisCofinsApur + Chr(13)
            SQL = SQL + " WHERE  CstCofins BETWEEN '01' AND    '05'" + Chr(13)
            SQL = SQL + " AND    Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND    CodCont IN ('01','02','03','04','31','32','51','71')" + Chr(13)
            SQL = SQL + " AND    AliqCofins>0" + Chr(13)
            SQL = SQL + " AND    Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " GROUP BY CodCont,AliqCofins" + Chr(13)
            SQL = SQL + " ORDER BY CodCont,AliqCofins" + Chr(13)
            Set TblConsM610 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM610.EOF) Then
                TblConsM610.MoveFirst
                While Not (TblConsM610.EOF)
                    GoSub M610
                    TblConsM610.MoveNext
                Wend
            End If
            Set TblConsM610 = Nothing
            TblConsM600.MoveNext
        Wend
    End If
    Set TblConsM600 = Nothing
    Exit Sub
M600:
    '****************************************************************************************************************************
    If Presumido = False Then
        '************************************************************************************************************************
       'VlrSdo=mval(TblConsM600("Cofins"))-TotVlCred-TotCredDescAnt
       'VlrSdo101=Round(VlrSdo*Fator101,2)
       'VlrSdo201=VlrSdo-VlrSdo101
        '************************************************************************************************************************
       'If VlrSdo101<0 Then
        '************************************************************************************************************************
       '    SQL=" SELECT Registro FROM   LivSpedPisCofins1500"+Chr(13)
       '    SQL=SQL+" WHERE  Data BETWEEN "+MsqlDat(DataInicio)+" AND    "+MsqlDat(DataTermino)+Chr(13)
       '    SQL=SQL+" AND    Empresa="+MSqlStr(EmpConsolidado)+Chr(13)
       '    SQL=SQL+" AND    CodCred="+MSqlStr("101")+Chr(13)
       '    SQL=SQL+" ORDER BY VlCredDescEfd DESC"+Chr(13)
       '    Set TblCons200Aj=AbreTabela.SqlSELECT(SQL)
       '    Registro=TblCons200Aj("Registro")
       '    Set TblCons200Aj=Nothing
        '************************************************************************************************************************
       '    SQL="UPDATE LivSpedPisCofins1500 SET"+Chr(13)
       '    SQL=SQL+" VlCredDescEfd=VlCredDescEfd+"+MSqlNum(VlrSdo101)+Chr(13)
       '    SQL=SQL+" WHERE  Registro="+MSqlStr(Registro)
       '    AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       '    SQL="UPDATE LivSpedPisCofins1500 SET"+Chr(13)
       '    SQL=SQL+" SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout"+Chr(13)
       '    SQL=SQL+" WHERE  Registro="+MSqlStr(Registro)
       '    AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       '    TotCredDescAnt=TotCredDescAnt+VlrSdo101
        '************************************************************************************************************************
       'End If
        '************************************************************************************************************************
       'If VlrSdo201<0 Then
        '************************************************************************************************************************
       '    SQL=" SELECT Registro FROM   LivSpedPisCofins1500"+Chr(13)
       '    SQL=SQL+" WHERE  Data BETWEEN "+MsqlDat(DataInicio)+" AND    "+MsqlDat(DataTermino)+Chr(13)
       '    SQL=SQL+" AND    Empresa="+MSqlStr(EmpConsolidado)+Chr(13)
       '    SQL=SQL+" AND    CodCred="+MSqlStr("201")+Chr(13)
       '    SQL=SQL+" ORDER BY VlCredDescEfd DESC"+Chr(13)
       '    Set TblCons200Aj=AbreTabela.SqlSELECT(SQL)
       '    Registro=TblCons200Aj("Registro")
       '    Set TblCons200Aj=Nothing
        '************************************************************************************************************************
       '    SQL="UPDATE LivSpedPisCofins1500 SET"+Chr(13)
       '    SQL=SQL+" VlCredDescEfd=VlCredDescEfd+"+MSqlNum(VlrSdo201)+Chr(13)
       '    SQL=SQL+" WHERE  Registro="+MSqlStr(Registro)
       '    AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       '    SQL="UPDATE LivSpedPisCofins1500 SET"+Chr(13)
       '    SQL=SQL+" SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout"+Chr(13)
       '    SQL=SQL+" WHERE  Registro="+MSqlStr(Registro)
       '    AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
       '    TotCredDescAnt=TotCredDescAnt+VlrSdo201
        '************************************************************************************************************************
       'End If
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = " SELECT TO_NUMBER(NVL(MAX(Registro),'0'))+1 AS Registro FROM   LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE  SUBSTR(Registro,1,2)=" + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = EmpConsolidado + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM600 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " VlTotContNcper," + Chr(13)
    SQL = SQL + " VlTotCredDesc," + Chr(13)
    SQL = SQL + " VlTotCredDescAnt," + Chr(13)
    SQL = SQL + " VlTotContNcDev," + Chr(13)
    SQL = SQL + " VlRetNc," + Chr(13)
    SQL = SQL + " VlOutDedNc," + Chr(13)
    SQL = SQL + " VlContNcRec," + Chr(13)
    SQL = SQL + " VlTotContCumPer," + Chr(13)
    SQL = SQL + " VlRetCum," + Chr(13)
    SQL = SQL + " VlOutDedCum," + Chr(13)
    SQL = SQL + " VlContCumRec," + Chr(13)
    SQL = SQL + " VlTotContRec)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                           'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                     'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                 'Data
    If Presumido = False Then
        SQL = SQL + MSqlNum(MVal(TblConsM600("Cofins"))) + "," + Chr(13)          'VlTotContNcper
    Else
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
    End If
    If Indicador = "0" Then
        SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                      'VlTotCredDesc
        SQL = SQL + MSqlNum(TotCredDescAnt) + "," + Chr(13)                 'VlTotCredDescAnt
        If Presumido = False Then
            SQL = SQL + MSqlNum(MVal(TblConsM600("Cofins")) - TotVlCred - TotCredDescAnt) + "," + Chr(13) 'VlTotContNcDev
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlRetNc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlOutDedNc
        If Presumido = False Then
            SQL = SQL + MSqlNum(MVal(TblConsM600("Cofins")) - TotVlCred - TotCredDescAnt - 0 - 0) + "," + Chr(13) 'VlContNcCred
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
        End If
        If Presumido = False Then
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                         'VlTotContCumPer
        Else
            SQL = SQL + MSqlNum(MVal(TblConsM600("Cofins"))) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlRetCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlOutDedCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlContCumRec
        SQL = SQL + MSqlNum(MVal(TblConsM600("Cofins")) - TotVlCred - TotCredDescAnt - 0 - 0) + ")" 'VlTotContRec + Chr(13)
    Else
        If TotVlCredDeb > 0 Then
            If MVal(TblConsM600("Cofins")) - TotVlCredDeb - TotCredDescAnt < 0 Then
                TotCredDescAnt = 0
            End If
            SQL = SQL + MSqlNum(TotVlCredDeb) + "," + Chr(13)               'VlTotCredDesc
            SQL = SQL + MSqlNum(TotCredDescAnt) + "," + Chr(13)             'VlTotCredDescAnt
            If Presumido = False Then
                If MVal(TblConsM600("Cofins")) - TotVlCredDeb - TotCredDescAnt < 0 Then
                   SQL = SQL + MSqlNum(MVal(TblConsM600("Cofins")) - TotVlCredDeb - TotCredDescAnt) + "," + Chr(13) 'VlTotContNcDev
                Else
                   SQL = SQL + MSqlNum(MVal(TblConsM600("Cofins")) - TotVlCredDeb - TotCredDescAnt) + "," + Chr(13)
                End If
            Else
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                  'VlTotCredDesc
            SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                  'VlTotCredDescAnt
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                          'VlTotContNcDev
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlRetNc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlOutDedNc
        If TotVlCredDeb > 0 Then
            If Presumido = False Then
                SQL = SQL + MSqlNum(MVal(TblConsM600("Cofins")) - TotVlCredDeb - TotCredDescAnt - 0 - 0) + "," + Chr(13) 'VlContNcRec
            Else
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                          'VlContNcRec
        End If
        If Presumido = False Then
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                          'VlTotContCumPer
        Else
            SQL = SQL + MSqlNum(MVal(TblConsM600("Cofins"))) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlRetCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlOutDedCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'VlContCumRec
        SQL = SQL + MSqlNum(0) + ")" + Chr(13)                              'VlTotContRec
    End If
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    '************************************* AJUSTE M600 ******************************************************************
    '********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlTOTCredDesc = VlTOTCredDesc + VlTotContNcDev ," + Chr(13)
    SQL = SQL + " VlTotContNcDev = 0" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   ABS(VlTotContNcDev) = " + MSqlNum(0.01) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = " SELECT SUM(VlRDedCofins) AS Total" + Chr(13)
    SQL = SQL + " FROM  LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND   IndNatDed='0'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF700 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    If TotalF700 <> 0 Then
        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
        SQL = SQL + " VlOutDedNc=" + MSqlNum(TotalF700) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlRDedCofins) AS Total" + Chr(13)
    SQL = SQL + " FROM  LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    SQL = SQL + " AND   IndNatDed='1'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF700 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    If TotalF700 <> 0 Then
        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
        SQL = SQL + " VlOutDedCum=" + MSqlNum(TotalF700) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If AjustarOutrosDebitos = False Then
        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
        SQL = SQL + " VlContNcRec=VlTotContNcDev-VlRetNc-VlOutDedNc " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
        SQL = SQL + " VlContCumRec=VlTotContCumPer-VlRetCum-VlOutDedCum " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
        SQL = SQL + " VlTotContRec=VlContNcRec+VlContCumRec " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT Registro,VlTotContNcdev" + Chr(13)
    SQL = SQL + " FROM  LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND    " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa " + EmpresaBase + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Registro = TblCons("Registro")
        VlTotContNcDev = MVal(TblCons("VlTotContNcdev"))
        Set TblCons = Nothing
        If VlTotContNcDev < 0 Then
            SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
            SQL = SQL + " VlTotContNcdev=VlTotContNcdev+" + MSqlNum(Abs(VlTotContNcDev)) + "," + Chr(13)
            SQL = SQL + " VlContNcRec=VlContNcRec+" + MSqlNum(Abs(VlTotContNcDev)) + "," + Chr(13)
            SQL = SQL + " VlTotContRec=VlTotContRec+" + MSqlNum(Abs(VlTotContNcDev)) + "," + Chr(13)
            SQL = SQL + " VlTOTCredDesc=VlTOTCredDesc-" + MSqlNum(Abs(VlTotContNcDev)) + " " + Chr(13)
            SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Return
M610:
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM610 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " CodCont," + Chr(13)
    SQL = SQL + " VlRecBrt," + Chr(13)
    SQL = SQL + " VlBcCont," + Chr(13)
    SQL = SQL + " AliqCofins," + Chr(13)
    SQL = SQL + " QuantBcCofins," + Chr(13)
    SQL = SQL + " AliqCofinsQuant," + Chr(13)
    SQL = SQL + " VlContApur," + Chr(13)
    SQL = SQL + " VlAjusAcres," + Chr(13)
    SQL = SQL + " VlAjusReduc," + Chr(13)
    SQL = SQL + " VlContDifer," + Chr(13)
    SQL = SQL + " VlContDiferAnt," + Chr(13)
    SQL = SQL + " VlContPer)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                          'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                    'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                'Data
    SQL = SQL + MSqlStr(TblConsM610("CodCont")) + "," + Chr(13)            'CodCont
    SQL = SQL + MSqlNum(TblConsM610("Total")) + "," + Chr(13)              'VlRecBrt
    SQL = SQL + MSqlNum(TblConsM610("BaseCofins")) + "," + Chr(13)         'VlBcCont
    SQL = SQL + MSqlNum(TblConsM610("AliqCofins")) + "," + Chr(13)         'AliqCofins
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'QuantBcCofins
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'AliqCofinsQuant
    SQL = SQL + MSqlNum(TblConsM610("Cofins")) + "," + Chr(13)             'VlContApur
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'VlAjusAcres
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'VlAjusReduc
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                'VlContDifer
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                'VlContDiferAnt
    SQL = SQL + MSqlNum(TblConsM610("Cofins")) + ")" + Chr(13)             'VlContPer
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM610 SET" + Chr(13)
    SQL = SQL + " VlBContAjus = NVL (VlBcCont,0)  + NVL (VlAjusAcres,0) -NVL (VlAjusReducBcCofins,0)" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    Return
End Sub
Private Sub Registro_M400()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M400 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M400 "
    LblMns.Caption = "M400-Debito de PisPasep": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM400" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM410" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT TO_NUMBER(MAX(Registro)) + 1 AS Registro FROM LivSpedPisCofinsM400" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Registro,1,2) = " + MSqlStr(EmpConsolidado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = EmpConsolidado + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M400 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT A.CstPis,B.Descricao,SUM(A.Total) AS Total" + Chr(13)
    SQL = SQL + " FROM  " + TabLivSpedPisCofinsApur + " A,LivStributariaPisCofins B" + Chr(13)
    SQL = SQL + " WHERE A.CstPis BETWEEN '04' AND '09'" + Chr(13)
    SQL = SQL + " AND   A.CstPis <> '05'" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.CstPis = B.Codigo" + Chr(13)
    SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " GROUP BY A.CstPis,B.Descricao" + Chr(13)
    SQL = SQL + " ORDER BY A.CstPis,B.Descricao"
    Set TblConsM400 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM400.EOF) Then
        TblConsM400.MoveFirst
        While Not (TblConsM400.EOF)
            GoSub M400
            '********************************************************************************************************************
            '********************************************* REGISTRO M410 ********************************************************
            '********************************************************************************************************************
            SQL = " SELECT A.NatRec,A.CstPis,B.Descricao,SUM(A.Total) AS Total" + Chr(13)
            SQL = SQL + " FROM  " + TabLivSpedPisCofinsApur + " A,LivStributariaPisCofins B" + Chr(13)
            SQL = SQL + " WHERE A.CstPis BETWEEN '04' AND '49'" + Chr(13)
            SQL = SQL + " AND   A.CstPis <> '05'" + Chr(13)
            SQL = SQL + " AND   A.CstPis = B.Codigo" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstPis = " + MSqlStr(TblConsM400("CstPis")) + Chr(13)
            SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " GROUP BY A.NatRec,A.CstPis,B.Descricao" + Chr(13)
            SQL = SQL + " ORDER BY A.NatRec,A.CstPis,B.Descricao"
            Set TblConsM410 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM410.EOF) Then
                TblConsM410.MoveFirst
                While Not (TblConsM410.EOF)
                    GoSub M410
                    TblConsM410.MoveNext
                Wend
            End If
            Set TblConsM410 = Nothing
            TblConsM400.MoveNext
        Wend
    End If
    Set TblConsM400 = Nothing
    Exit Sub
M400:
    '****************************************************************************************************************************
    Registro = PFormat(Registro + 1, "##########")
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM400 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " CstPis," + Chr(13)
    SQL = SQL + " VlTotRec," + Chr(13)
    SQL = SQL + " CodCta," + Chr(13)
    SQL = SQL + " DescCompl)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM400("CstPis")) + "," + Chr(13)                     'CstPis
    SQL = SQL + MSqlNum(TblConsM400("Total")) + "," + Chr(13)                      'VlTotRec
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'CodCta
    SQL = SQL + MSqlStr(TblConsM400("Descricao")) + ")" + Chr(13)                  'DescCompl
    AbreTabela.SqlSELECT (SQL)
    Return
M410:
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM410 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " NatRec," + Chr(13)
    SQL = SQL + " VlRec," + Chr(13)
    SQL = SQL + " CodCta," + Chr(13)
    SQL = SQL + " DescCompl)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM410("NatRec")) + "," + Chr(13)                     'NatRec
    SQL = SQL + MSqlNum(TblConsM410("Total")) + "," + Chr(13)                      'VlRec
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'CodCta
    SQL = SQL + MSqlStr(TblConsM410("Descricao")) + ")" + Chr(13)                  'DescCompl
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
Private Sub Registro_M800()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M800 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M800 "
    LblMns.Caption = "M800-Debito de CofinsPasep": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM800" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM810" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  TO_NUMBER(MAX(Registro)) + 1 AS Registro FROM LivSpedPisCofinsM800" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Registro,1,2) = " + MSqlStr(EmpConsolidado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = EmpConsolidado + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M800 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT A.CstCofins,B.Descricao,SUM(A.Total) AS Total" + Chr(13)
    SQL = SQL + " FROM  " + TabLivSpedPisCofinsApur + " A,LivStributariaPisCofins B" + Chr(13)
    SQL = SQL + " WHERE A.CstCofins BETWEEN '04' AND '09'" + Chr(13)
    SQL = SQL + " AND   A.CstCofins <> '05'" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.CstCofins = B.Codigo" + Chr(13)
    SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " GROUP BY A.CstCofins,B.Descricao" + Chr(13)
    SQL = SQL + " ORDER BY A.CstCofins,B.Descricao"
    Set TblConsM800 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM800.EOF) Then
        TblConsM800.MoveFirst
        While Not (TblConsM800.EOF)
            GoSub M800
            '********************************************************************************************************************
            '********************************************* REGISTRO M810 ********************************************************
            '********************************************************************************************************************
            SQL = " SELECT A.NatRec,A.CstCofins,B.Descricao,SUM(A.Total) AS Total" + Chr(13)
            SQL = SQL + " FROM  " + TabLivSpedPisCofinsApur + " A,LivStributariaPisCofins B" + Chr(13)
            SQL = SQL + " WHERE A.CstCofins BETWEEN '04' AND '49'" + Chr(13)
            SQL = SQL + " AND   A.CstCofins <> '05'" + Chr(13)
            SQL = SQL + " AND   A.CstCofins = B.Codigo" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstCofins = " + MSqlStr(TblConsM800("CstCofins")) + Chr(13)
            SQL = SQL + " AND   A.Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " GROUP BY A.NatRec,A.CstCofins,B.Descricao" + Chr(13)
            SQL = SQL + " ORDER BY A.NatRec,A.CstCofins,B.Descricao"
            Set TblConsM810 = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsM810.EOF) Then
                TblConsM810.MoveFirst
                While Not (TblConsM810.EOF)
                    GoSub M810
                    TblConsM810.MoveNext
                Wend
            End If
            Set TblConsM810 = Nothing
            TblConsM800.MoveNext
        Wend
    End If
    Set TblConsM800 = Nothing
    Exit Sub
M800:
    '****************************************************************************************************************************
    Registro = PFormat(Registro + 1, "##########")
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM800 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " CstCofins," + Chr(13)
    SQL = SQL + " VlTotRec," + Chr(13)
    SQL = SQL + " CodCta," + Chr(13)
    SQL = SQL + " DescCompl)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM800("CstCofins")) + "," + Chr(13)                  'CstCofins
    SQL = SQL + MSqlNum(TblConsM800("Total")) + "," + Chr(13)                      'VlTotRec
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'CodCta
    SQL = SQL + MSqlStr(TblConsM800("Descricao")) + ")" + Chr(13)                  'DescCompl
    AbreTabela.SqlSELECT (SQL)
    Return
M810:
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivSpedPisCofinsM810 (" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " NatRec," + Chr(13)
    SQL = SQL + " VlRec," + Chr(13)
    SQL = SQL + " CodCta," + Chr(13)
    SQL = SQL + " DescCompl)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
    SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)                            'Empresa
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM810("NatRec")) + "," + Chr(13)                     'NatRec
    SQL = SQL + MSqlNum(TblConsM810("Total")) + "," + Chr(13)                      'VlRec
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'CodCta
    SQL = SQL + MSqlStr(TblConsM810("Descricao")) + ")" + Chr(13)                  'DescCompl
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
'********************************************************************************************************************************
Private Sub CalculoAjuste()
    '***************************************************************************************************************************
    Dim CalculoAjusteOk                                                             As Boolean
    '***************************************************************************************************************************
    If ProcDescIcms = True Then GoTo 5000
    '***************************************************************************************************************************
    SQL = " SELECT R1050 FROM   LivCadEmpresa  WHERE Codigo  " + EmpresaBase + Chr(13)
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsLivEmpresa.EOF) Then
        TblConsLivEmpresa.MoveFirst
        '***********************************************************************************************************************
        If MNull(TblConsLivEmpresa("R1050")) = "" Then
            Set TblConsLivEmpresa = Nothing
            GoTo 5000
        End If
        '***********************************************************************************************************************
    End If
    Set TblConsLivEmpresa = Nothing
    '***************************************************************************************************************************
    Me.Caption = "Calculo do Ajuste"
    LblMns.Caption = "Calculo do Ajuste Direto da Apuração": DoEvents
    '***************************************************************************************************************************
    SQL = " SELECT Cnpj FROM   CadEmpresa WHERE Codigo " + Mid(EmpresaBase, 1, 8) + ")" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CnpjEmpresaBase = PFormat(TblCons("Cnpj"), " {##############}")
    Set TblCons = Nothing
    '***************************************************************************************************************************
    '********************************************* REGISTRO 1050 ***************************************************************
    '***************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofins1050" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(DataInicio, DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************************************************************
    '********************************************* REGISTRO M215 ***************************************************************
    '***************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM215" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(DataInicio, DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************************************************************
    '********************************************* REGISTRO M615 ***************************************************************
    '***************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM615" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(DataInicio, DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************************************************************
    CalculoAjusteOk = False
    SQL = " SELECT * FROM   LivCadEmpresa  WHERE Codigo  " + EmpresaBase + Chr(13)
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsLivEmpresa.EOF) Then
        TblConsLivEmpresa.MoveFirst
        '***********************************************************************************************************************
        Ind_Aj_Bc = MNull(TblConsLivEmpresa("R1050"))
        Num_Rec = MNull(TblConsLivEmpresa("R1050_Processo"))
        Info_Compl = MNull(TblConsLivEmpresa("R1050_Info_Compl"))
        '***********************************************************************************************************************
        R1050CodAjBc = MNull(TblConsLivEmpresa("R1050"))
        R1050_Processo = MNull(TblConsLivEmpresa("R1050_Processo"))
        R1050_Descr_Aj_Bc = MNull(TblConsLivEmpresa("R1050_Descr_Aj_Bc"))
        R1050_Conta = MNull(TblConsLivEmpresa("R1050_Conta"))
        R1050_Info_Compl = MNull(TblConsLivEmpresa("R1050_Info_Compl"))
        '***********************************************************************************************************************
        While Not (TblConsLivEmpresa.EOF)
            If TblConsLivEmpresa("R1050") = "01" _
                Or TblConsLivEmpresa("R1050") = "02" _
                Or TblConsLivEmpresa("R1050") = "21" _
                Or TblConsLivEmpresa("R1050") = "41" _
                Or TblConsLivEmpresa("R1050") = "42" Then
                CalculoAjusteOk = True
            End If
            TblConsLivEmpresa.MoveNext
        Wend
    End If
    Set TblConsLivEmpresa = Nothing
    '***************************************************************************************************************************
    Ind_Aprop = "01"
    '***************************************************************************************************************************
    If CalculoAjusteOk = True Then
        '***********************************************************************************************************************
        SQL = " SELECT SUM (ValorIcms) AS ValorIcms" + Chr(13)
        SQL = SQL + " FROM   (" + Chr(13)
        SQL = SQL + "       SELECT" + Chr(13)
        SQL = SQL + "       SUM (I.ValorIcms) AS ValorIcms" + Chr(13)
        SQL = SQL + "       FROM   VendaPedido V," + Chr(13)
        SQL = SQL + "              VendaPedidoItem I" + Chr(13)
        SQL = SQL + "       WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "       AND   V.Empresa " + EmpresaBase + Chr(13)
        SQL = SQL + "       AND   V.DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + "       AND   V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "       AND   V.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "       AND   V.Cfop IN (SELECT Codigo FROM   LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "       AND   SUBSTR (V.Cfop,2,3) NOT IN ('605','602')" + Chr(13)
        SQL = SQL + "       AND   V.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "       AND   V.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "       AND   V.SituacaoDocFiscal NOT IN ('02','04')" + Chr(13)
        SQL = SQL + "       AND   I.ValorIcms<>0" + Chr(13)
        SQL = SQL + "       AND   I.Pis = 0" + Chr(13)
        SQL = SQL + "       AND   I.CstPis<>'01'" + Chr(13)
        SQL = SQL + "       UNION All" + Chr(13)
        SQL = SQL + "       SELECT" + Chr(13)
        SQL = SQL + "       SUM(ValorIcms) AS ValorIcms" + Chr(13)
        SQL = SQL + "       FROM LivCte" + Chr(13)
        SQL = SQL + "       WHERE Emissao BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + "       " + PLstSel("A", FrmLivSpedPisCofins.ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
        SQL = SQL + "       AND   SUBSTR (Cfop,2,3) NOT IN ('605','602')" + Chr(13)
        SQL = SQL + "       AND   Situacao NOT IN ('02','04')" + Chr(13)
        SQL = SQL + "       AND   ValorIcms<>0" + Chr(13)
        SQL = SQL + "       AND   ValorPis = 0" + Chr(13)
        SQL = SQL + "       AND   CstPisCofins<>'01'" + Chr(13)
        SQL = SQL + "       AND   Situacao <> '05'" + Chr(13)
        SQL = SQL + "       UNION All" + Chr(13)
        SQL = SQL + "       SELECT" + Chr(13)
        SQL = SQL + "       SUM (I.ValorIcms) AS ValorIcms" + Chr(13)
        SQL = SQL + "       FROM   VendaEcf V," + Chr(13)
        SQL = SQL + "              VendaEcfCupom C," + Chr(13)
        SQL = SQL + "              VendaEcfCupomItem I" + Chr(13)
        SQL = SQL + "       WHERE V.Registro = C.Registro" + Chr(13)
        SQL = SQL + "       AND   C.Cupom = I.Cupom" + Chr(13)
        SQL = SQL + "       AND   V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "       AND   V.Empresa " + EmpresaBase + Chr(13)
        SQL = SQL + "       AND   V.Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + "       AND   V.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "       AND   C.Situacao = '00'" + Chr(13)
        SQL = SQL + "       AND   I.ValorIcms<>0" + Chr(13)
        SQL = SQL + "       AND   I.Pis = 0" + Chr(13)
        SQL = SQL + "       AND   I.CstPis<>'01'" + Chr(13)
        SQL = SQL + " )" + Chr(13)
        Set TblCons1050 = AbreTabela.SqlSELECT(SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO 1050 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT MAX (Registro) FROM   LivSpedPisCofins1050 WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsReg = AbreTabela.SqlSELECT(SQL)
        Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
        Set TblConsReg = Nothing
        Registro = EmpConsolidado + Mid(Registro, 3)
        '***********************************************************************************************************************
        SQL = " INSERT INTO LivSpedPisCofins1050 (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " Ind_Aj_Bc," + Chr(13)
        SQL = SQL + " CnpjEstabel," + Chr(13)
        SQL = SQL + " Vl_Aj_Tot," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst01," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst02," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst03," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst04," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst05," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst06," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst07," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst08," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst09," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst49," + Chr(13)
        SQL = SQL + " Vl_Aj_Cst99," + Chr(13)
        SQL = SQL + " Ind_Aprop," + Chr(13)
        SQL = SQL + " Num_Rec," + Chr(13)
        SQL = SQL + " Info_Compl)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)
        SQL = SQL + MSqlStr(Ind_Aj_Bc) + "," + Chr(13)
        SQL = SQL + MSqlStr(CnpjEmpresaBase) + "," + Chr(13)
        SQL = SQL + MSqlNum(TblCons1050("ValorIcms")) + "," + Chr(13)
        SQL = SQL + MSqlNum(TblCons1050("ValorIcms")) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlStr(Ind_Aprop) + "," + Chr(13)
        SQL = SQL + MSqlStr(Num_Rec) + "," + Chr(13)
        SQL = SQL + MSqlStr(Info_Compl) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        '***************************************** PIS ***************************************************************************
        '*************************************************************************************************************************
        '***************************************** REGISTRO M210 *****************************************************************
        '*************************************************************************************************************************
        SQL = " SELECT ReduzIcmsM210 FROM LivCadEmpresa WHERE Codigo " + Replace(EmpresaBase, "´", "                                                  '") + Chr(13)
        Set TblConsReduzIcmsM210 = AbreTabela.SqlSELECT(SQL)
        ReduzIcmsM210 = MNull(TblConsReduzIcmsM210("ReduzIcmsM210"))
        Set TblConsReduzIcmsM210 = Nothing
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET" + Chr(13)
        SQL = SQL + " VlAjusReduc = " + MSqlNum(0) + Chr(13)
        If ReduzIcmsM210 <> "" Then
            SQL = SQL + "," + " VlAjusReducBcPis = " + MSqlNum(TblCons1050("ValorIcms")) + Chr(13)
        End If
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCont = " + MSqlStr("01") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET" + Chr(13)
        SQL = SQL + " VlBContAjus = NVL (VlBcCont,0)  + NVL (VlAjusAcres,0) -NVL (VlAjusReducBcPis,0)" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCont = " + MSqlStr("01") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET" + Chr(13)
        SQL = SQL + " VlContApur = VlBContAjus*AliqPis/100," + Chr(13)
        SQL = SQL + " VlContPer = VlBContAjus*AliqPis/100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCont = " + MSqlStr("01") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO M200 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlContPer) AS VlContPer" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM210" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsM210 = AbreTabela.SqlSELECT(SQL)
        VlContPer = TblConsM210("VlContPer")
        Set TblConsM210 = Nothing
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
        SQL = SQL + " VlTotContNcPer = " + MSqlNum(VlContPer) + " " + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO M215 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT MAX (Registro) FROM   LivSpedPisCofinsM215 WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsReg = AbreTabela.SqlSELECT(SQL)
        Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
        Set TblConsReg = Nothing
        Registro = EmpConsolidado + Mid(Registro, 3)
        '***********************************************************************************************************************
        SQL = " INSERT INTO LivSpedPisCofinsM215 (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " IndAjBc," + Chr(13)
        SQL = SQL + " VlAjBc," + Chr(13)
        SQL = SQL + " R1050CodAjBc," + Chr(13)
        SQL = SQL + " R1050_Processo," + Chr(13)
        SQL = SQL + " R1050_Descr_Aj_Bc," + Chr(13)
        SQL = SQL + " DtRef," + Chr(13)
        SQL = SQL + " R1050_Conta," + Chr(13)
        SQL = SQL + " CnpjEstabel," + Chr(13)
        SQL = SQL + " R1050_Info_Compl)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + MSqlNum(TblCons1050("ValorIcms")) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050CodAjBc) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050_Processo) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050_Descr_Aj_Bc) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050_Conta) + "," + Chr(13)
        SQL = SQL + MSqlStr(CnpjEmpresaBase) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050_Info_Compl) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO 1100 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlCredDescEfd) AS VlCredDescEfd" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
        VlCredDescEfd = MVal(TblCons1100("VlCredDescEfd"))
        Set TblCons1100 = Nothing
        '***********************************************************************************************************************
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " ORDER BY CodCred" + Chr(13)
        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons1100.EOF) Then
            TblCons1100.MoveFirst
            While Not (TblCons1100.EOF)
                '***************************************************************************************************************
                If VlCredDescEfd <> 0 Then
                    '***********************************************************************************************************
                    VlCredDescEfdDif = TblCons1100("VlCredDescEfd") - (Round(TblCons1100("VlCredDescEfd") * (VlContPer / VlCredDescEfd), 2))
                    '***********************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                    SQL = SQL + " VlCredDescEfd = VlCredDescEfd-" + MSqlNum(VlCredDescEfdDif) + Chr(13)
                    SQL = SQL + " WHERE CodCred = " + MSqlStr(TblCons1100("CodCred")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblCons1100("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblCons1100("Empresa")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '***********************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                    SQL = SQL + " VlCrAproveitado = VlCrAproveitado-" + MSqlNum(VlCredDescEfdDif) + " " + Chr(13)
                    SQL = SQL + " WHERE CodCred = " + MSqlStr(TblCons1100("CodCred")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblCons1100("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblCons1100("Empresa")) + Chr(13)
                    SQL = SQL + " AND   VlCrAproveitado >=" + MSqlNum(VlCredDescEfdDif)
                    AbreTabela.SqlSELECT (SQL)
                    '***********************************************************************************************************
                End If
                '***************************************************************************************************************
                TblCons1100.MoveNext
            Wend
        End If
        Set TblCons1100 = Nothing
        '***********************************************************************************************************************
        '***************************************** REGISTRO M100 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlCredDesc) AS VlCredDesc" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
        VlCredDesc = TblConsM100("VlCredDesc")
        Set TblConsM100 = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT SUM (DECODE (IndAj,'0',-VlAj,VlAj)) AS VlAj" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM110" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
        Set TblConsM110 = AbreTabela.SqlSELECT(SQL)
        VlAj101 = MVal(TblConsM110("VlAj"))
        Set TblConsM110 = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT SUM (DECODE (IndAj,'0',-VlAj,VlAj)) AS VlAj" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM110" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
        Set TblConsM110 = AbreTabela.SqlSELECT(SQL)
        VlAj201 = MVal(TblConsM110("VlAj"))
        Set TblConsM110 = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT VlCredDisp" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
        Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
        VlCredDisp101 = MVal(TblConsM100("VlCredDisp"))
        Set TblConsM100 = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT VlCredDisp" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
        Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
        VlCredDisp201 = MVal(TblConsM100("VlCredDisp"))
        Set TblConsM100 = Nothing
        '*************************************************************************************************************************
        VlCredDesc201 = Round(Fator201 * VlCredDesc, 2)
        VlCredDesc101 = VlCredDesc - VlCredDesc201
        '*************************************************************************************************************************
        If VlCredDisp101 + VlAj101 < VlCredDesc101 Or VlCredDisp201 + VlAj201 < VlCredDesc201 Then
           VlCredDesc201 = Round(((VlCredDisp201 + VlAj201) / ((VlCredDisp101 + VlAj101) + (VlCredDisp201 + VlAj201))) * VlCredDesc, 2)
           VlCredDesc101 = VlCredDesc - VlCredDesc201
            '*********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
            SQL = SQL + " VlCredDesc = " + MSqlNum(VlCredDesc101) + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
            SQL = SQL + " VlCredDesc = " + MSqlNum(VlCredDesc201) + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
        End If
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
        SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc101) + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
        SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc201) + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        If (EmpConsolidado = "00" And VlAj101 > 0) Or EmpConsolidado <> "00" Then
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " VlCredApu = VlCredApu -" + MSqlNum(Abs(VlAj101)) + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*************************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " VlCredApu = VlCredApu -" + MSqlNum(Abs(VlAj201)) + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
        SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
        SQL = SQL + " SdCredDispEfd=VlTotCredApu-VlCredDescPaant-VlCredperpaant-VlCredDCOmppaant" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
        SQL = SQL + " SldCredFim=SdCredDispEfd-VlCredDescEfd-VlCredpeRefD-VlCredDCOmpefd-VlCredtrans-VlCredout" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " ORDER BY CodCred" + Chr(13)
        Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsM100.EOF) Then
            TblConsM100.MoveFirst
            While Not (TblConsM100.EOF)
                '***************************************************************************************************************
                SQL = " SELECT SUM (DECODE (IndAj,'0',-VlAj,VlAj)) AS VlAj" + Chr(13)
                SQL = SQL + " FROM   LivSpedPisCofinsM110" + Chr(13)
                SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                Set TblConsM110 = AbreTabela.SqlSELECT(SQL)
                VLAj = MVal(TblConsM110("VlAj"))
                Set TblConsM110 = Nothing
                '***************************************************************************************************************
                If VLAj <> 0 Then
                    If VLAj < 0 Then
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                        SQL = SQL + " VlAjusReduc = VlAjusReduc+" + MSqlNum(Abs(VLAj)) + "," + Chr(13)
                        SQL = SQL + " VlCredDisp = VlCredDisp-" + MSqlNum(Abs(VLAj)) + " " + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM100("Registro")) + Chr(13)
                        SQL = SQL + " AND   Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                        SQL = SQL + " VlSaldo = VlSaldo -" + MSqlNum(Abs(VLAj)) + " " + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                        SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                        SQL = SQL + " SdCredDispEfd=VlTotCredApu-VlCredDescPaant-VlCredperpaant-VlCredDCOmppaant" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                        SQL = SQL + " SldCredFim=SdCredDispEfd-VlCredDescEfd-VlCredpeRefD-VlCredDCOmpefd-VlCredtrans-VlCredout" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                    Else
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                        SQL = SQL + " VlAjusAcres = VlAjusAcres+" + MSqlNum(VLAj) + "," + Chr(13)
                        SQL = SQL + " VlCredDisp = VlCredDisp+" + MSqlNum(VLAj) + " " + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM100("Registro")) + Chr(13)
                        SQL = SQL + " AND   Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                        SQL = SQL + " VlSaldo = VlSaldo +" + MSqlNum(VLAj) + Chr(13)
                        SQL = SQL + " VlCredApu = VlCredApu +" + MSqlNum(VLAj) + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                        SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                        SQL = SQL + " SdCredDispEfd=VlTotCredApu-VlCredDescPaant-VlCredperpaant-VlCredDCOmppaant" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                        SQL = SQL + " SldCredFim=SdCredDispEfd-VlCredDescEfd-VlCredpeRefD-VlCredDCOmpefd-VlCredtrans-VlCredout" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                    End If
                    '*************************************************************************************************************
                    VlCredDescDif = TblConsM100("VlCredDesc") - (Round(TblConsM100("VlCredDesc") * (VlContPer / VlCredDesc), 2))
                    '***********************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                    SQL = SQL + " VlCredDesc = VlCredDesc-" + MSqlNum(VlCredDescDif) + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM100("Registro")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '***********************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                    SQL = SQL + " SldCred = VlCredDisp-VlCredDesc" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM100("Registro")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '***********************************************************************************************************
                Else
                    '***********************************************************************************************************
                    SQL = " SELECT VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
                    SQL = SQL + " FROM   LivSpedPisCofinsM200" + Chr(13)
                    SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                    Set TblConsDif = AbreTabela.SqlSELECT(SQL)
                    Dif = MVal(TblConsDif(0))
                    Set TblConsM110 = Nothing
                    '***********************************************************************************************************
                    If Dif < 0 Then
                        '*******************************************************************************************************
                        Dif101 = Round(Dif * Fator101, 2)
                        Dif201 = Dif - Dif101
                        '*******************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                        SQL = SQL + "VlCredDesc = VlCredDesc + " + MSqlNum(Dif101) + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*******************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                        SQL = SQL + "VlCredDesc = VlCredDesc + " + MSqlNum(Dif201) + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*******************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                        SQL = SQL + " IndDescCred = '1'," + Chr(13)
                        SQL = SQL + " SldCred = VlCredDisp-VlCredDesc" + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '***********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
                        SQL = SQL + "VlTotCredDesc = VlTotCredDesc + " + MSqlNum(Dif) + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*******************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
                        SQL = SQL + "VlTotContNcPer = VlTotContNcPer + ((VlTotCredDesc+VlTotCredDescAnt)-VlTotContNcPer) " + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
                        SQL = SQL + " VlTotContNcDev = VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    '***********************************************************************************************************
                End If
                '*********************************************************************************************************
                SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
                SQL = SQL + " SldCred = VlCredDisp-VlCredDesc" + Chr(13)
                SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM100("Data")) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM100("Empresa")) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*********************************************************************************************************
                TblConsM100.MoveNext
            Wend
        End If
        Set TblConsM100 = Nothing
        '***********************************************************************************************************************
        '***************************************** REGISTRO M200 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlCredDesc) AS VlCredDesc" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
        VlCredDesc = TblConsM100("VlCredDesc")
        Set TblConsM100 = Nothing
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
        SQL = SQL + " VlTotCredDesc = " + MSqlNum(VlCredDesc) + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotCredDescAnt = VlTotCredDescAnt + VlTotContNcDev" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   ABS (VlTotContNcDev) < = .02" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContNcDev = VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlContNcRec = VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
        SQL = SQL + " VlTotContRec = VlContNcRec + VlContCumRec" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO M210 ***************************************************************
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM210 SET" + Chr(13)
        SQL = SQL + " VlBContAjus = NVL (VlBcCont,0) -NVL (VlAjusReducBcPis,0)" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO 1100 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT VlTotCredDescAnt" + Chr(13)
        SQL = SQL + "  FROM   LivSpedPisCofinsM200" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        Set TblConsM200 = AbreTabela.SqlSELECT(SQL)
        VlTotCredDescAnt = MVal(TblConsM200("VlTotCredDescAnt"))
        Set TblConsM200 = Nothing
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlCredDescEfd) AS VlCredDescEfd" + Chr(13)
        SQL = SQL + "  FROM   LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
        VlCredDescEfd = MVal(TblCons1100("VlCredDescEfd"))
        Set TblCons1100 = Nothing
        '***********************************************************************************************************************
        If MVal(VlTotCredDescAnt) <> MVal(VlCredDescEfd) Then
            SQL = " SELECT Registro" + Chr(13)
            SQL = SQL + " FROM   LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " ORDER BY VlCredDescEfd DESC" + Chr(13)
            Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
            TblCons1100.MoveFirst
            Registro = TblCons1100("Registro")
            Set TblCons1100 = Nothing
            '*******************************************************************************************************************
            Diferenca = Round(VlTotCredDescAnt - VlCredDescEfd, 2)
            '*******************************************************************************************************************
            If Diferenca > 0 Then
                '***************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                SQL = SQL + " VlCredDescEfd = VlCredDescEfd + " + MSqlNum(Diferenca) + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '***************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
                SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '***************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                SQL = SQL + " SdCredDispEfd=Vltotcredapu-VlcredDescPaant-Vlcredperpaant-VlcredDCOmppaant" + Chr(13)
                SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '***************************************************************************************************************
            End If
            '*******************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*******************************************************************************************************************
        End If
        '***********************************************************************************************************************
        
        
        
        '***********************************************************************************************************************
        '***************************************** COFINS **********************************************************************
        '***********************************************************************************************************************
        '***************************************** REGISTRO M610 ***************************************************************
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET" + Chr(13)
        SQL = SQL + " VlAjusReduc = " + MSqlNum(0) + Chr(13)
        If ReduzIcmsM210 <> "" Then
            SQL = SQL + "," + " VlAjusReducBcCofins = " + MSqlNum(TblCons1050("ValorIcms")) + Chr(13)
        End If
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCont = " + MSqlStr("01") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET" + Chr(13)
        SQL = SQL + " VlBContAjus = NVL (VlBcCont,0)  + NVL (VlAjusAcres,0) -NVL (VlAjusReducBcCofins,0)" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCont = " + MSqlStr("01") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET" + Chr(13)
        SQL = SQL + " VlContApur = VlBContAjus*AliqCofins/100," + Chr(13)
        SQL = SQL + " VlContPer = VlBContAjus*AliqCofins/100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCont = " + MSqlStr("01") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO M600 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlContPer) AS VlContPer" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM610" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsM610 = AbreTabela.SqlSELECT(SQL)
        VlContPer = TblConsM610("VlContPer")
        Set TblConsM610 = Nothing
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
        SQL = SQL + " VlTotContNcPer = " + MSqlNum(VlContPer) + " " + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO M615 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT MAX (Registro) FROM   LivSpedPisCofinsM615 WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsReg = AbreTabela.SqlSELECT(SQL)
        Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
        Set TblConsReg = Nothing
        Registro = EmpConsolidado + Mid(Registro, 3)
        '***********************************************************************************************************************
        SQL = " INSERT INTO LivSpedPisCofinsM615 (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " IndAjBc," + Chr(13)
        SQL = SQL + " VlAjBc," + Chr(13)
        SQL = SQL + " R1050CodAjBc," + Chr(13)
        SQL = SQL + " R1050_Processo," + Chr(13)
        SQL = SQL + " R1050_Descr_Aj_Bc," + Chr(13)
        SQL = SQL + " DtRef," + Chr(13)
        SQL = SQL + " R1050_Conta," + Chr(13)
        SQL = SQL + " CnpjEstabel," + Chr(13)
        SQL = SQL + " R1050_Info_Compl)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlStr(EmpConsolidado) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + MSqlNum(TblCons1050("ValorIcms")) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050CodAjBc) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050_Processo) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050_Descr_Aj_Bc) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050_Conta) + "," + Chr(13)
        SQL = SQL + MSqlStr(CnpjEmpresaBase) + "," + Chr(13)
        SQL = SQL + MSqlStr(R1050_Info_Compl) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO 1500 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlCredDescEfd) AS VlCredDescEfd" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
        VlCredDescEfd = MVal(TblCons1500("VlCredDescEfd"))
        Set TblCons1500 = Nothing
        '***********************************************************************************************************************
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " ORDER BY CodCred" + Chr(13)
        Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons1500.EOF) Then
            TblCons1500.MoveFirst
            While Not (TblCons1500.EOF)
                '***************************************************************************************************************
                If VlCredDescEfd <> 0 Then
                    '***********************************************************************************************************
                    VlCredDescEfdDif = TblCons1500("VlCredDescEfd") - (Round(TblCons1500("VlCredDescEfd") * (VlContPer / VlCredDescEfd), 2))
                    '***********************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                    SQL = SQL + " VlCredDescEfd = VlCredDescEfd-" + MSqlNum(VlCredDescEfdDif) + " " + Chr(13)
                    SQL = SQL + " WHERE CodCred = " + MSqlStr(TblCons1500("CodCred")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblCons1500("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblCons1500("Empresa")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '***********************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                    SQL = SQL + " VlCrAproveitado = VlCrAproveitado-" + MSqlNum(VlCredDescEfdDif) + " " + Chr(13)
                    SQL = SQL + " WHERE CodCred = " + MSqlStr(TblCons1500("CodCred")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblCons1500("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblCons1500("Empresa")) + Chr(13)
                    SQL = SQL + " AND   VlCrAproveitado >=" + MSqlNum(VlCredDescEfdDif)
                    AbreTabela.SqlSELECT (SQL)
                    '***********************************************************************************************************
                End If
                '***************************************************************************************************************
                TblCons1500.MoveNext
            Wend
        End If
        Set TblCons1500 = Nothing
        '***********************************************************************************************************************
        '***************************************** REGISTRO M500 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlCredDesc) AS VlCredDesc" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
        VlCredDesc = TblConsM500("VlCredDesc")
        Set TblConsM500 = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT SUM (DECODE (IndAj,'0',-VlAj,VlAj)) AS VlAj" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM510" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
        Set TblConsM510 = AbreTabela.SqlSELECT(SQL)
        VlAj101 = MVal(TblConsM510("VlAj"))
        Set TblConsM510 = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT SUM (DECODE (IndAj,'0',-VlAj,VlAj)) AS VlAj" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM510" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
        Set TblConsM510 = AbreTabela.SqlSELECT(SQL)
        VlAj201 = MVal(TblConsM510("VlAj"))
        Set TblConsM510 = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT VlCredDisp" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
        Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
        VlCredDisp101 = MVal(TblConsM500("VlCredDisp"))
        Set TblConsM500 = Nothing
        '*************************************************************************************************************************
        SQL = " SELECT VlCredDisp" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
        Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
        VlCredDisp201 = MVal(TblConsM500("VlCredDisp"))
        Set TblConsM500 = Nothing
        '*************************************************************************************************************************
        VlCredDesc201 = Round(Fator201 * VlCredDesc, 2)
        VlCredDesc101 = VlCredDesc - VlCredDesc201
        '*************************************************************************************************************************
        If VlCredDisp101 + VlAj101 < VlCredDesc101 Or VlCredDisp201 + VlAj201 < VlCredDesc201 Then
           VlCredDesc201 = Round(((VlCredDisp201 + VlAj201) / ((VlCredDisp101 + VlAj101) + (VlCredDisp201 + VlAj201))) * VlCredDesc, 2)
           VlCredDesc101 = VlCredDesc - VlCredDesc201
            '*********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
            SQL = SQL + " VlCredDesc = " + MSqlNum(VlCredDesc101) + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
            SQL = SQL + " VlCredDesc = " + MSqlNum(VlCredDesc201) + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
        End If
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
        SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc101) + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
        SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc201) + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        If (EmpConsolidado = "00" And VlAj101 > 0) Or EmpConsolidado <> "00" Then
            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
            SQL = SQL + " VlCredApu = VlCredApu -" + MSqlNum(Abs(VlAj101)) + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*************************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
            SQL = SQL + " VlCredApu = VlCredApu -" + MSqlNum(Abs(VlAj201)) + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
        SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
        SQL = SQL + " SdCredDispEfd=VlTotCredApu-VlCredDescPaant-VlCredperpaant-VlCredDCOmppaant" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
        SQL = SQL + " SldCredFim=SdCredDispEfd-VlCredDescEfd-VlCredpeRefD-VlCredDCOmpefd-VlCredtrans-VlCredout" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " ORDER BY CodCred" + Chr(13)
        Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsM500.EOF) Then
            TblConsM500.MoveFirst
            While Not (TblConsM500.EOF)
                '***************************************************************************************************************
                SQL = " SELECT SUM (DECODE (IndAj,'0',-VlAj,VlAj)) AS VlAj" + Chr(13)
                SQL = SQL + " FROM   LivSpedPisCofinsM510" + Chr(13)
                SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                Set TblConsM510 = AbreTabela.SqlSELECT(SQL)
                VLAj = MVal(TblConsM510("VlAj"))
                Set TblConsM510 = Nothing
                '***************************************************************************************************************
                If VLAj <> 0 Then
                    If VLAj < 0 Then
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                        SQL = SQL + " VlAjusReduc = VlAjusReduc+" + MSqlNum(Abs(VLAj)) + "," + Chr(13)
                        SQL = SQL + " VlCredDisp = VlCredDisp-" + MSqlNum(Abs(VLAj)) + " " + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM500("Registro")) + Chr(13)
                        SQL = SQL + " AND   Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                        SQL = SQL + " VlSaldo = VlSaldo -" + MSqlNum(Abs(VLAj)) + " " + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                        SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                        SQL = SQL + " SdCredDispEfd=VlTotCredApu-VlCredDescPaant-VlCredperpaant-VlCredDCOmppaant" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                        SQL = SQL + " SldCredFim=SdCredDispEfd-VlCredDescEfd-VlCredpeRefD-VlCredDCOmpefd-VlCredtrans-VlCredout" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                    Else
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                        SQL = SQL + " VlAjusAcres = VlAjusAcres+" + MSqlNum(VLAj) + "," + Chr(13)
                        SQL = SQL + " VlCredDisp = VlCredDisp+" + MSqlNum(VLAj) + " " + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM500("Registro")) + Chr(13)
                        SQL = SQL + " AND   Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                        SQL = SQL + " VlSaldo = VlSaldo +" + MSqlNum(VLAj) + Chr(13)
                        SQL = SQL + " VlCredApu = VlCredApu +" + MSqlNum(VLAj) + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                        SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                        SQL = SQL + " SdCredDispEfd=VlTotCredApu-VlCredDescPaant-VlCredperpaant-VlCredDCOmppaant" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                        SQL = SQL + " SldCredFim=SdCredDispEfd-VlCredDescEfd-VlCredpeRefD-VlCredDCOmpefd-VlCredtrans-VlCredout" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*********************************************************************************************************
                    End If
                    '*************************************************************************************************************
                    VlCredDescDif = TblConsM500("VlCredDesc") - (Round(TblConsM500("VlCredDesc") * (VlContPer / VlCredDesc), 2))
                    '***********************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                    SQL = SQL + " VlCredDesc = VlCredDesc-" + MSqlNum(VlCredDescDif) + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM500("Registro")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '***********************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                    SQL = SQL + " SldCred = VlCredDisp-VlCredDesc" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsM500("Registro")) + Chr(13)
                    SQL = SQL + " AND   Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '***********************************************************************************************************
                Else
                    '***********************************************************************************************************
                    SQL = " SELECT VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
                    SQL = SQL + " FROM   LivSpedPisCofinsM600" + Chr(13)
                    SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                    SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                    Set TblConsDif = AbreTabela.SqlSELECT(SQL)
                    Dif = MVal(TblConsDif(0))
                    Set TblConsM510 = Nothing
                    '***********************************************************************************************************
                    If Dif < 0 Then
                        '*******************************************************************************************************
                        Dif101 = Round(Dif * Fator101, 2)
                        Dif201 = Dif - Dif101
                        '*******************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                        SQL = SQL + "VlCredDesc = VlCredDesc + " + MSqlNum(Dif101) + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr("101") + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*******************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                        SQL = SQL + "VlCredDesc = VlCredDesc + " + MSqlNum(Dif201) + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                        SQL = SQL + " AND   CodCred = " + MSqlStr("201") + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*******************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                        SQL = SQL + " IndDescCred = '1'," + Chr(13)
                        SQL = SQL + " SldCred = VlCredDisp-VlCredDesc" + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*******************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
                        SQL = SQL + "VlTotCredDesc = VlTotCredDesc + " + MSqlNum(Dif) + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '*******************************************************************************************************
                        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
                        SQL = SQL + "VlTotContNcPer = VlTotContNcPer + ((VlTotCredDesc+VlTotCredDescAnt)-VlTotContNcPer) " + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
                        SQL = SQL + " VlTotContNcDev = VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
                        SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                        SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    '***********************************************************************************************************
                End If
                '*********************************************************************************************************
                SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
                SQL = SQL + " SldCred = VlCredDisp-VlCredDesc" + Chr(13)
                SQL = SQL + " WHERE Data = " + MSqlDat(TblConsM500("Data")) + Chr(13)
                SQL = SQL + " AND   Empresa = " + MSqlStr(TblConsM500("Empresa")) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*********************************************************************************************************
                TblConsM500.MoveNext
            Wend
        End If
        Set TblConsM500 = Nothing
        '***********************************************************************************************************************
        '***************************************** REGISTRO M600 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlCredDesc) AS VlCredDesc" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
        VlCredDesc = TblConsM500("VlCredDesc")
        Set TblConsM500 = Nothing
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
        SQL = SQL + " VlTotCredDesc = " + MSqlNum(VlCredDesc) + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotCredDescAnt = VlTotCredDescAnt + VlTotContNcDev" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   ABS (VlTotContNcDev) < = .02" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContNcDev = VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlContNcRec = VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
        SQL = SQL + " VlTotContRec = VlContNcRec + VlContCumRec" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO M610 ***************************************************************
        '***********************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM610 SET" + Chr(13)
        SQL = SQL + " VlBContAjus = NVL (VlBcCont,0) -NVL (VlAjusReducBcCofins,0)" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************************************************************************
        '***************************************** REGISTRO 1500 ***************************************************************
        '***********************************************************************************************************************
        SQL = " SELECT VlTotCredDescAnt" + Chr(13)
        SQL = SQL + "  FROM   LivSpedPisCofinsM600" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        Set TblConsM600 = AbreTabela.SqlSELECT(SQL)
        VlTotCredDescAnt = MVal(TblConsM600("VlTotCredDescAnt"))
        Set TblConsM600 = Nothing
        '***********************************************************************************************************************
        SQL = " SELECT SUM (VlCredDescEfd) AS VlCredDescEfd" + Chr(13)
        SQL = SQL + "  FROM   LivSpedPisCofins1500" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
        VlCredDescEfd = MVal(TblCons1500("VlCredDescEfd"))
        Set TblCons1500 = Nothing
        '***********************************************************************************************************************
        If MVal(VlTotCredDescAnt) <> MVal(VlCredDescEfd) Then
            SQL = " SELECT Registro" + Chr(13)
            SQL = SQL + " FROM   LivSpedPisCofins1500" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " ORDER BY VlCredDescEfd DESC" + Chr(13)
            Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
            TblCons1500.MoveFirst
            Registro = TblCons1500("Registro")
            Set TblCons1500 = Nothing
            '*******************************************************************************************************************
            Diferenca = Round(VlTotCredDescAnt - VlCredDescEfd, 2)
            '*******************************************************************************************************************
            If Diferenca > 0 Then
                '***************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " VlCredDescEfd = VlCredDescEfd + " + MSqlNum(Diferenca) + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '***************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " VlTotCredApu=VlCredApu+VlCredExtApu" + Chr(13)
                SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '***************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " SdCredDispEfd=Vltotcredapu-VlcredDescPaant-Vlcredperpaant-VlcredDCOmppaant" + Chr(13)
                SQL = SQL + " WHERE  Registro=" + MSqlStr(Registro) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '***************************************************************************************************************
            End If
            '*******************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
            SQL = SQL + " SldCredFim=SdCredDispEfd-VlcredDescEfd-VlcredpeRefD-VlcredDCOmpefd-Vlcredtrans-Vlcredout" + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*******************************************************************************************************************
        End If
        '***********************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
5000
    '****************************************************************************************************************************
    '********************************************** REGISTRO M200 ***************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM (VlCredDesc) AS VlCredDesc" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
    VlCredDesc = TblConsM100("VlCredDesc")
    Set TblConsM100 = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlTotCredDesc = " + MSqlNum(VlCredDesc) + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
    SQL = SQL + " VlTotCredDescAnt = VlTotCredDescAnt + VlTotContNcDev" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   ABS (VlTotContNcDev) < = .02" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt AS Saldo" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
    Saldo = TblConsSdo("Saldo")
    Set TblConsSdo = Nothing
    '****************************************************************************************************************************
    If Abs(Saldo) = 0.01 Then
        SQL = " SELECT MIN(Registro) AS RegistroM100" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
        RegistroM100 = TblConsM100("RegistroM100")
        Set TblConsM100 = Nothing
        '****************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM100 SET " + Chr(13)
        SQL = SQL + " VlCred = VlCred+" + MSqlNum(Saldo) + "," + Chr(13)
        SQL = SQL + " VlCredDisp = VlCredDisp+" + MSqlNum(Saldo) + "," + Chr(13)
        SQL = SQL + " VlCredDesc = VlCredDesc+" + MSqlNum(Saldo) + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroM100) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        GoTo 5000
    End If
    '*****************************************************************************************************************************
    CalculoAjuste5000
    '*****************************************************************************************************************************
6000
    '****************************************************************************************************************************
    '********************************************** REGISTRO M600 ***************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM (VlCredDesc) AS VlCredDesc" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
    VlCredDesc = TblConsM500("VlCredDesc")
    Set TblConsM500 = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlTotCredDesc = " + MSqlNum(VlCredDesc) + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotCredDescAnt = VlTotCredDescAnt + VlTotContNcDev" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   ABS (VlTotContNcDev) < = .02" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt AS Saldo" + Chr(13)
    SQL = SQL + " FROM   LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
    Saldo = TblConsSdo("Saldo")
    Set TblConsSdo = Nothing
    '****************************************************************************************************************************
    If Abs(Saldo) = 0.01 Then
        SQL = " SELECT MIN(Registro) AS RegistroM500" + Chr(13)
        SQL = SQL + " FROM   LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
        Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
        RegistroM500 = TblConsM500("RegistroM500")
        Set TblConsM500 = Nothing
        '****************************************************************************************************************************
        SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
        SQL = SQL + " VlCred = VlCred+" + MSqlNum(Saldo) + "," + Chr(13)
        SQL = SQL + " VlCredDisp = VlCredDisp+" + MSqlNum(Saldo) + "," + Chr(13)
        SQL = SQL + " VlCredDesc = VlCredDesc+" + MSqlNum(Saldo) + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroM500) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        GoTo 6000
    End If
    '*****************************************************************************************************************************
    CalculoAjuste6000
    '*****************************************************************************************************************************
End Sub
Private Sub CalculoAjuste5000()
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
    SQL = SQL + " VlTotContNcDev = VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
    SQL = SQL + " VlContNcRec = VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET " + Chr(13)
    SQL = SQL + " VlTotContRec = VlContNcRec + VlContCumRec" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
End Sub
Private Sub CalculoAjuste6000()
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotContNcDev = VlTotContNcPer-VlTotCredDesc-VlTotCredDescAnt" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlContNcRec = VlTotContNcDev-VlRetNc-VlOutDedNc" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotContRec = VlContNcRec + VlContCumRec" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND   " + MSqlDat(DataTermino) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
End Sub
Private Sub Credito1100_1500_Ajus()
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd = SdCredDispEfd ," + Chr(13)
    SQL = SQL + " SldCredFim = " + MSqlNum(0) + Chr(13)
    SQL = SQL + " WHERE Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   SldCredFim < 0" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd = SdCredDispEfd ," + Chr(13)
    SQL = SQL + " SldCredFim = " + MSqlNum(0) + Chr(13)
    SQL = SQL + " WHERE Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   SldCredFim < 0" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlSaldo=" + MSqlNum(0) + Chr(13)
    SQL = SQL + " WHERE Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   VlSaldo<0"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlSaldo=" + MSqlNum(0) + Chr(13)
    SQL = SQL + " WHERE Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   VlSaldo<0"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
End Sub
Private Sub Credito1100_1500_Mes()
    '*****************************************************************************************************************************
    SQL = "SELECT * " + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofins1100" + Chr(13)
    SQL = SQL + " WHERE Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
    SQL = SQL + " AND   Data = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   SldCredFim < 0" + Chr(13)
    SQL = SQL + " ORDER BY CodCred"
    Set TblConsSldCredFim = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsSldCredFim.EOF) Then
        TblConsSldCredFim.MoveFirst
        While Not (TblConsSldCredFim.EOF)
            '*********************************************************************************************************************
            SQL = "DROP TABLE X_Tmp"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " CREATE TABLE X_Tmp AS" + Chr(13)
            SQL = SQL + " SELECT * FROM LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsSldCredFim("Registro"))
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " SELECT MAX(Registro) AS Registro FROM   LivSpedPisCofins1100 WHERE  Empresa=" + MSqlStr(EmpConsolidado) + Chr(13)
            Set TblConsReg = AbreTabela.SqlSELECT(SQL)
            Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
            Set TblConsReg = Nothing
            '*********************************************************************************************************************
            Registro = EmpConsolidado + Mid(Registro, 3)
            '*********************************************************************************************************************
            VlCredDesc = Abs(TblConsSldCredFim("SldCredFim")) + TblConsSldCredFim("SdCredDispEfd")
            '*********************************************************************************************************************
            SQL = " UPDATE X_Tmp SET" + Chr(13)
            SQL = SQL + " Registro = " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + " DataBaseCredito = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
            SQL = SQL + " VlCredApu = " + MSqlNum(VlCredDesc) + "," + Chr(13)
            SQL = SQL + " VlCredExtApu = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " VlTotCredApu = " + MSqlNum(VlCredDesc) + "," + Chr(13)
            SQL = SQL + " VlCredDescPaant = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " VlCredperpaant = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " VlCredDCOmppaant = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " SdCredDispEfd = " + MSqlNum(VlCredDesc) + "," + Chr(13)
            SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc) + "," + Chr(13)
            SQL = SQL + " VlCredpeRefD = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " VlCredDCOmpefd = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " VlCredtrans = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " VlCredout = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " SldCredFim = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " VlCrAproveitado = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " VlSaldo = " + MSqlNum(VlCredDesc) + "," + Chr(13)
            SQL = SQL + " VlSaldoAnterior = " + MSqlNum(VlCredDesc) + " " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " INSERT INTO LivSpedPisCofins1100" + Chr(13)
            SQL = SQL + " SELECT * FROM  X_Tmp"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " VlCredDescEfd = SdCredDispEfd ," + Chr(13)
            SQL = SQL + " SldCredFim = " + MSqlNum(0) + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsSldCredFim("Registro"))
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
            TblConsSldCredFim.MoveNext
            '*********************************************************************************************************************
        Wend
        '*************************************************************************************************************************
    End If
    Set TblConsSldCredFim = Nothing
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    CalculoAjuste
    '*****************************************************************************************************************************
    Credito1100_1500_Ajus
    '*****************************************************************************************************************************
   ' Credito1100_1500_Mes
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    FrmLivSpedPisCofins.Show
    '*****************************************************************************************************************************
End Sub


