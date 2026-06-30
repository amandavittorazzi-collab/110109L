VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmLivSpedPisCofinsCalc_Teste 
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
   Icon            =   "FrmLivSpedPisCofinsCalc_Teste.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame SSFrame1 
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
         Caption         =   "CST 53"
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
         Left            =   3200
         TabIndex        =   2
         Top             =   4400
         Visible         =   0   'False
         Width           =   4875
      End
      Begin VB.Image Image1 
         Height          =   1620
         Left            =   4590
         Picture         =   "FrmLivSpedPisCofinsCalc_Teste.frx":030A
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
End
Attribute VB_Name = "FrmLivSpedPisCofinsCalc_Teste"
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
Dim VlrDebitoPis As Double
Dim VlrCreditoPis As Double
Dim VlrDebitoCofins As Double
Dim VlrCreditoCofins As Double
Dim Indicador As String
Dim Presumido As Boolean
Dim Apurar1100_1500_Pis As Double
Dim Apurar1100_1500_Cofins As Double
Dim Apurar1100_1500_BasePis As Double
Dim Apurar1100_1500_BaseCofins As Double
Dim Apurado1100_1500 As Boolean
Dim Consolidado1100_1500 As Boolean
'********************************************************************************************************************************
Dim Tributado      As Double
Dim NaoTributado   As Double
Dim Exportacao     As Double
Dim Cumulativo     As Double
Dim Total          As Double
'********************************************************************************************************************************
Dim SaldoPis       As Double
Dim SaldoPis101    As Double
Dim SaldoPis201    As Double
Dim SaldoCofins    As Double
Dim SaldoCofins101 As Double
Dim SaldoCofins201 As Double
Private Sub Form_Load()
    '****************************************************************************************************************************
    Dim Cst50 As Boolean
    Dim Cst53 As Boolean
    '****************************************************************************************************************************
    Cst50 = False
    Cst53 = False
    '****************************************************************************************************************************
    DataInicio = Left(Transfer, 10)
    DataTermino = Mid(Transfer, 12, 10)
    EmpresaBase = Mid(Transfer, 22)
    If InStr(EmpresaBase, ",") <> 0 Then
       Consolidado1100_1500 = True
    End If
    '****************************************************************************************************************************
    SQL = " SELECT CstPis FROM " + TabLivSpedPisCofinsApur + "" + Chr(13)
    SQL = SQL + " WHERE CstPis BETWEEN '50' AND '53'" + Chr(13)
    SQL = SQL + " AND Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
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
        MsgBox "Existem Cst 50 e 53 !!!" + Chr(13) + Chr(13) + "Favor Analisar ..." + Chr(13) + Chr(13) + "NÃO CALCULADO", vbCritical, "Atenção"
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Cst50 = True And Cst53 = False Then
        On Error Resume Next
            FrmLivSpedPisCofinsCalcCst50.Show
            Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    LblCst.Visible = True
    Me.Show
    Me.Hide
    FrmLivSpedPisCofins.Hide
    Msg = MsgBox("Deseja Calcular as Receitas para as Empresas Selecionadas ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção!")
    Me.Show: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If Msg = vbYes Then
        Calcular0111
    End If
    '****************************************************************************************************************************
    SQL = " SELECT  SUM(RecBruNcumTribMi) AS Tributado,SUM(RecBruNcumNtMi) AS NaoTributado,SUM(RecBruNcumExp) AS Exportacao,SUM(RecBruCum) AS Cumulativo,SUM(RecBruTotal) AS Total" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
    Tributado = MVal(TblConsM500("Tributado"))
    NaoTributado = MVal(TblConsM500("NaoTributado"))
    Exportacao = MVal(TblConsM500("Exportacao"))
    Cumulativo = MVal(TblConsM500("Cumulativo"))
    Total = MVal(TblConsM500("Total"))
    Set TblConsM500 = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If MNull(TblConsLivEmpresa("Lucropresumido")) = "" Then
       Presumido = False
    Else
       Presumido = True
    End If
    '****************************************************************************************************************************
    SQL = " SELECT  ROUND(SUM(BasePis*AliqPis/100),2) AS VlrDebitoPis, ROUND(SUM(BaseCofins*AliqCofins/100),2) AS VlrDebitoCofins" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND   CstPis BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("03")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlrDebitoPis = MVal(TblCons("VlrDebitoPis"))
    VlrDebitoCofins = MVal(TblCons("VlrDebitoCofins"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT  ROUND(SUM(BasePis*AliqPis/100),2) AS VlrCreditoPis, ROUND(SUM(BaseCofins*AliqCofins/100),2) AS VlrCreditoCofins" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND   CstPis BETWEEN " + MSqlStr("50") + " AND " + MSqlStr("66")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlrCreditoPis = MVal(TblCons("VlrCreditoPis"))
    VlrCreditoCofins = MVal(TblCons("VlrCreditoCofins"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Credito1100_1500
    '****************************************************************************************************************************
    VlrCreditoPis = VlrCreditoPis + Ant_101Pis + Ant_201Pis
    VlrCreditoCofins = VlrCreditoCofins + Ant_101Cofins + Ant_201Cofins
    '****************************************************************************************************************************
    If VlrDebitoPis - VlrCreditoPis < 0 Then
        Indicador = "1"
    Else
        Indicador = "0"
    End If
    '****************************************************************************************************************************
    TotVlCred = 0
    TotVlCredDeb = 0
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

    
    
    
    
    
    
    
    
    
    
    
    
    
    
'    'Calcular
'    '****************************************************************************************************************************
'    'Calcular1100_1500_Dupl
'    '****************************************************************************************************************************
'    Calcular1100
'    '****************************************************************************************************************************
'    '****************************************************************************************************************************
'    Calcular1500
'    '****************************************************************************************************************************
'    Calcular
'    '****************************************************************************************************************************
'    CalcularM100
'    CalcularM500
'    '****************************************************************************************************************************
'    CalcularM200
'    CalcularM600
'    '****************************************************************************************************************************
'    Apurado1100_1500 = True
'    '****************************************************************************************************************************
'    Calcular1100
'    '****************************************************************************************************************************
'    Calcular1500
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub Credito1100_1500()
    '****************************************************************************************************************************
    QUICKACCESS     gerar agora somente a apr
    Dim VlSaldo        As Double
    Dim VlSaldo101     As Double
    Dim VlSaldo201     As Double
    Dim VlCredDesc    As Double
    Dim VlCredDesc101 As Double
    Dim VlCredDesc201 As Double
    '****************************************************************************************************************************
    Me.Caption = "Processando : 1100/1500"
    LblMns.Caption = "1100/1500-Saldos de PisPasep/Cofins": DoEvents
    '****************************************************************************************************************************
    SaldoPis = Round(VlrDebitoPis - VlrCreditoPis, 2)
    SaldoCofins = Round(VlrDebitoCofins - VlrCreditoCofins, 2)
    '****************************************************************************************************************************
    SaldoPis101 = Round(SaldoPis * Tributado / Total, 2)
    SaldoPis201 = SaldoPis - SaldoPis101
    '****************************************************************************************************************************
    SaldoCofins101 = Round(SaldoCofins * Tributado / Total, 2)
    SaldoCofins201 = SaldoCofins - SaldoCofins101
    '****************************************************************************************************************************
    SQL = "DELETE LivSpedPisCofins1100APR" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND (Data >= " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "      OR" + Chr(13)
    SQL = SQL + "      DataApr >= " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "     )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE LivSpedPisCofins1100" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Data >= " + MsqlDat(MDataPri(TblWorkEmp("Data")))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE LivSpedPisCofins1500APR" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND (Data >= " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "      OR" + Chr(13)
    SQL = SQL + "      DataApr >= " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "     )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE LivSpedPisCofins1500" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Data >= " + MsqlDat(MDataPri(TblWorkEmp("Data")))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT MAX(Registro) AS Registro" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT MAX(Registro) AS Registro FROM LivSpedPisCofins1100 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       UNION" + Chr(13)
    SQL = SQL + "       SELECT MAX(Registro) AS Registro FROM LivSpedPisCofins1500 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
    Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
    Set TblConsReg = Nothing
    '****************************************************************************************************************************
    Registro = TblWorkEmp("Empresa") + Mid(Registro, 3)
    Registro101 = Registro
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivSpedPisCofins1100(" + Chr(13)
    SQL = SQL + "Registro ,                 " + Chr(13)
    SQL = SQL + "Empresa ,                  " + Chr(13)
    SQL = SQL + "Data ,                     " + Chr(13)
    SQL = SQL + "DataBaseCredito ,          " + Chr(13)
    SQL = SQL + "OrigCred ,                 " + Chr(13)
    SQL = SQL + "CnpjSuc ,                  " + Chr(13)
    SQL = SQL + "CodCred ,                  " + Chr(13)
    SQL = SQL + "VlCredApu ,                " + Chr(13)
    SQL = SQL + "VlCredExtApu ,             " + Chr(13)
    SQL = SQL + "Vltotcredapu ,             " + Chr(13)
    SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
    SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
    SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
    SQL = SQL + "SDCReddispefd ,            " + Chr(13)
    SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
    SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
    SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
    SQL = SQL + "Vlcredtrans ,              " + Chr(13)
    SQL = SQL + "Vlcredout ,                " + Chr(13)
    SQL = SQL + "SlDCRedFim )               " + Chr(13)
    SQL = SQL + "VALUES(                    " + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + "'01'                                    ," + Chr(13)
    SQL = SQL + "''                                      ," + Chr(13)
    SQL = SQL + MSqlStr("101") + "                       ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivSpedPisCofins1500(" + Chr(13)
    SQL = SQL + "Registro ,                 " + Chr(13)
    SQL = SQL + "Empresa ,                  " + Chr(13)
    SQL = SQL + "Data ,                     " + Chr(13)
    SQL = SQL + "DataBaseCredito ,          " + Chr(13)
    SQL = SQL + "OrigCred ,                 " + Chr(13)
    SQL = SQL + "CnpjSuc ,                  " + Chr(13)
    SQL = SQL + "CodCred ,                  " + Chr(13)
    SQL = SQL + "VlCredApu ,                " + Chr(13)
    SQL = SQL + "VlCredExtApu ,             " + Chr(13)
    SQL = SQL + "Vltotcredapu ,             " + Chr(13)
    SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
    SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
    SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
    SQL = SQL + "SDCReddispefd ,            " + Chr(13)
    SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
    SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
    SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
    SQL = SQL + "Vlcredtrans ,              " + Chr(13)
    SQL = SQL + "Vlcredout ,                " + Chr(13)
    SQL = SQL + "SlDCRedFim )               " + Chr(13)
    SQL = SQL + "VALUES(                    " + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + "'01'                                    ," + Chr(13)
    SQL = SQL + "''                                      ," + Chr(13)
    SQL = SQL + MSqlStr("101") + "                       ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Registro = MFormat(MVal(Registro) + 1, "##########")
    '****************************************************************************************************************************
    Registro = TblWorkEmp("Empresa") + Mid(Registro, 3)
    Registro201 = Registro
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivSpedPisCofins1100(" + Chr(13)
    SQL = SQL + "Registro ,                 " + Chr(13)
    SQL = SQL + "Empresa ,                  " + Chr(13)
    SQL = SQL + "Data ,                     " + Chr(13)
    SQL = SQL + "DataBaseCredito ,          " + Chr(13)
    SQL = SQL + "OrigCred ,                 " + Chr(13)
    SQL = SQL + "CnpjSuc ,                  " + Chr(13)
    SQL = SQL + "CodCred ,                  " + Chr(13)
    SQL = SQL + "VlCredApu ,                " + Chr(13)
    SQL = SQL + "VlCredExtApu ,             " + Chr(13)
    SQL = SQL + "Vltotcredapu ,             " + Chr(13)
    SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
    SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
    SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
    SQL = SQL + "SDCReddispefd ,            " + Chr(13)
    SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
    SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
    SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
    SQL = SQL + "Vlcredtrans ,              " + Chr(13)
    SQL = SQL + "Vlcredout ,                " + Chr(13)
    SQL = SQL + "SlDCRedFim )               " + Chr(13)
    SQL = SQL + "VALUES(                    " + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + "'01'                                    ," + Chr(13)
    SQL = SQL + "''                                      ," + Chr(13)
    SQL = SQL + MSqlStr("201") + "                       ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivSpedPisCofins1500(" + Chr(13)
    SQL = SQL + "Registro ,                 " + Chr(13)
    SQL = SQL + "Empresa ,                  " + Chr(13)
    SQL = SQL + "Data ,                     " + Chr(13)
    SQL = SQL + "DataBaseCredito ,          " + Chr(13)
    SQL = SQL + "OrigCred ,                 " + Chr(13)
    SQL = SQL + "CnpjSuc ,                  " + Chr(13)
    SQL = SQL + "CodCred ,                  " + Chr(13)
    SQL = SQL + "VlCredApu ,                " + Chr(13)
    SQL = SQL + "VlCredExtApu ,             " + Chr(13)
    SQL = SQL + "Vltotcredapu ,             " + Chr(13)
    SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
    SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
    SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
    SQL = SQL + "SDCReddispefd ,            " + Chr(13)
    SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
    SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
    SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
    SQL = SQL + "Vlcredtrans ,              " + Chr(13)
    SQL = SQL + "Vlcredout ,                " + Chr(13)
    SQL = SQL + "SlDCRedFim )               " + Chr(13)
    SQL = SQL + "VALUES(                    " + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
    SQL = SQL + "'01'                                    ," + Chr(13)
    SQL = SQL + "''                                      ," + Chr(13)
    SQL = SQL + MSqlStr("201") + "                       ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
    SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If SaldoPis101 <= 0 Then
        VlSaldo101 = Abs(SaldoPis101)
        VlCredDesc101 = 0
        VlSaldo = VlSaldo101
        VlCredDesc = VlCredDesc101
        Registro = Registro101
        GoSub Ajusta1100
    Else
        VlSaldo101 = Abs(SaldoPis101)
        VlCredDesc101 = 0
        '************************************************************************************************************************
        SQL = " SELECT M.Registro,MAX(M.SlDCRedFim) AS SlDCRedFim,SUM(A.VlCrAproveitado) AS VlCrAproveitado" + Chr(13)
        SQL = SQL + " FROM LivSpedPisCofins1100 M,LivSpedPisCofins1100Apr A"
        SQL = SQL + " WHERE M.Registro = A.Registro" + Chr(13)
        SQL = SQL + " AND   M.DataBaseCredito = " + MsqlDat(TblLivSpedPisCofinsAnterior("DataBaseCredito")) + Chr(13)
        SQL = SQL + " AND   M.CodCred = " + MSqlStr("101") + Chr(13)
        SQL = SQL + " GROUP BY M.Registro" + Chr(13)
        SQL = SQL + " ORDER BY M.DataBaseCredito,M.CodCred,M.Data" + Chr(13)
        SQL = SQL + " HAVING NVL(MAX(M.SlDCRedFim),0)-NVL(SUM(A.VlCrAproveitado),0) > 0" + Chr(13)
        Set TblLivSpedPisCofinsAnteriorApr = AbreTabela.SqlSELECT(SQL)
        If Not (TblLivSpedPisCofinsAnteriorApr.EOF) Then
            TblLivSpedPisCofinsAnteriorApr.MoveFirst
            While Not (TblLivSpedPisCofinsAnteriorApr.EOF)
                '****************************************************************************************************************
                SaldoCr1100 = MVal(TblLivSpedPisCofinsAnteriorApr("SlDCRedFim")) - MVal(TblLivSpedPisCofinsAnteriorApr("VlCrAproveitado"))
                '****************************************************************************************************************
                If VlSaldo101 > SaldoCr1100 Then
                    VlSaldo = SaldoCr1100
                Else
                    VlSaldo = SaldoCr1100
                    VlCredDesc = VlCredDesc101
                    Registro = Registro101
                    GoSub Ajusta1100
                    ' SQL = " INSERT INTO LivSpedPisCofins1100Apr" + Chr(13)
                    ' SQL = SQL + " SELECT Registro,Empresa,Data,Null,CodCred,0" + Chr(13)
                    ' SQL = SQL + " FROM  LivSpedPisCofins1100" + Chr(13)
                    ' SQL = SQL + " WHERE Data < " + MsqlDat(MDataPri(TblWorkEmp("Data")))
                    ' SQL = SQL + " MINUS" + Chr(13)
                    ' SQL = SQL + " SELECT Registro,Empresa,Data,Null,CodCred,0" + Chr(13)
                    ' SQL = SQL + " FROM  LivSpedPisCofins1100Apr" + Chr(13)
                    ' AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1100Apr SET" + Chr(13)
                    SQL = SQL + " VlCrAproveitado = " + MSqlStr(SaldoCr1100) + "," + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                    SQL = SQL + " AND   CodCred = " + MSqlStr(TblLivSpedPisCofinsAnterior("CodCred")) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    TblLivSpedPisCofinsAnteriorApr.MoveNext
                Wend
            End If
        End If
    End If
    '****************************************************************************************************************************
Ajusta1100:
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlCredApu = " + MSqlNum(VlSaldo) + "," + Chr(13)
    SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc) + " " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd =  " + MSqlNum(VlCredDesc) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
    SQL = SQL + " SldCredFim =  SdCredDispEfd - VlCredDescEfd - VlCredPerEfd - VlCredDCompEfd - VlCredTrans - VlCredOut" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    Return
    '****************************************************************************************************************************
Ajusta1500:
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlCredApu = " + MSqlNum(VlSaldo) + "," + Chr(13)
    SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc) + " " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlCredDescEfd =  " + MSqlNum(VlCredDesc) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
    SQL = SQL + " SldCredFim =  SdCredDispEfd - VlCredDescEfd - VlCredPerEfd - VlCredDCompEfd - VlCredTrans - VlCredOut" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    Return
    '****************************************************************************************************************************
    V101 = 0
    V201 = 0
    '****************************************************************************************************************************
    If Apurado1100_1500 = True Then
        '************************************************************************************************************************
        SQL = "   SELECT ROUND(DECODE(V.Tributado,0,0,(VlTotContNcper-VlTotCredDesc)/V.Total*V.Tributado),2) AS V101," + Chr(13)
        SQL = SQL + " ROUND(DECODE(V.NaoTributado,0,0,(VlTotContNcper-VlTotCredDesc)/V.Total*V.NaoTributado),2) AS V201" + Chr(13)
        SQL = SQL + "  FROM LivSpedPisCofinsM200 M," + Chr(13)
        SQL = SQL + "       (" + Chr(13)
        SQL = SQL + "         SELECT  SUM(RecBruncumtribmi) AS Tributado,SUM(RecBruncumntmi) AS NaoTributado,SUM(RecBruncumexp) AS Exportacao,SUM(RecBrucum) AS CuMulAtivo,SUM(RecBrutoTal) AS Total" + Chr(13)
        SQL = SQL + "         FROM LivSpedPisCofins0111" + Chr(13)
        SQL = SQL + "         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "         AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "        ) V" + Chr(13)
        SQL = SQL + "  WHERE M.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "  AND   M.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        Set TblConsApurarRat = AbreTabela.SqlSELECT(SQL)
        V101 = TblConsApurarRat("V101")
        V201 = TblConsApurarRat("V201")
        Set TblConsApurarRat = Nothing
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = " SELECT CodCred,SUM(VlSaldo-VlCredDesc) AS Apurar1100_1500_PisCalc,SUM(VlSaldo) AS VlSaldo,SUM(VlCredDesc) AS VlCredDesc FROM LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    '   SQL = SQL + " AND   VlSaldo-VlCredDesc > 0" + Chr(13)
    '    If Apurado1100_1500 = False Then
    '       SQL = SQL + " AND   SlDCRed > 0" + Chr(13)
    '    End If
    SQL = SQL + " GROUP BY CodCred"
    Set TblConsApurar1100_1500 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsApurar1100_1500.EOF) Then
        TblConsApurar1100_1500.MoveFirst
        While Not (TblConsApurar1100_1500.EOF)
            '********************************************************************************************************************
            Apurar1100_1500_PisCalc = TblConsApurar1100_1500("Apurar1100_1500_PisCalc")
            VlSaldo = TblConsApurar1100_1500("VlSaldo")
            VlCredDesc = TblConsApurar1100_1500("VlCredDesc")
            CodCredCalc = TblConsApurar1100_1500("CodCred")
            If Apurado1100_1500 = True Then
                If CodCredCalc = "101" Then
                    Apurar1100_1500_PisCalc = V101
                Else
                    Apurar1100_1500_PisCalc = V201
                End If
            End If
            '********************************************************************************************************************
            If CodCredCalc = "101" Then
                VlSaldo = VlSaldo + Apurar1100_1500_Ant_101Pis
            Else
                VlSaldo = VlSaldo + Apurar1100_1500_Ant_201Pis
            End If
            '********************************************************************************************************************
            If Apurar1100_1500_Pis >= 0 Then
                ' DARLAN 21/02/20217 - NAO USAR A DIFERENÇA E SIM VALOR DESCONTADO
                '                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                '                SQL = SQL + " VlCredDescEfd =  " + MSqlNum(Apurar1100_1500_PisCalc) + Chr(13)
                '                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                '                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                '                SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
                '                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                '                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                SQL = SQL + " VlCredDescEfd =  " + MSqlNum(0) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " SELECT VlSaldo,VlCredDesc,CodCred FROM LivSpedPisCofinsM100"
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   SlDCRed > 0" + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    VlSaldo = TblCons("VlSaldo")
                    VlCredDesc = TblCons("VlCredDesc")
                    CodCred = TblCons("CodCred")
                Else
                    VlSaldo = 0
                    VlCredDesc = 0
                    CodCred = CodCredCalc
                End If
                Set TblCons = Nothing
                '****************************************************************************************************************
                SQL = " SELECT Registro FROM LivSpedPisCofins1100" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   DataBaseCredito = " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                Set TblLivSpedPisCofins1100 = AbreTabela.SqlSELECT(SQL)
                If Not (TblLivSpedPisCofins1100.EOF) Then
                    '************************************************************************************************************
                    Registro = TblLivSpedPisCofins1100("Registro")
                    '************************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                    SQL = SQL + " CodCred = " + MSqlStr(CodCred) + "," + Chr(13)
                    SQL = SQL + " VlCredApu = " + MSqlNum(VlSaldo) + "," + Chr(13)
                    SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc) + " " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                Else
                    '************************************************************************************************************
                    SQL = "SELECT MAX(Registro) FROM LivSpedPisCofins1100 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
                    Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
                    Set TblConsReg = Nothing
                    Registro = TblWorkEmp("Empresa") + Mid(Registro, 3)
                    '************************************************************************************************************
                    SQL = "INSERT INTO LivSpedPisCofins1100(" + Chr(13)
                    SQL = SQL + "Registro ,                 " + Chr(13)
                    SQL = SQL + "Empresa ,                  " + Chr(13)
                    SQL = SQL + "Data ,                     " + Chr(13)
                    SQL = SQL + "DataBaseCredito ,          " + Chr(13)
                    SQL = SQL + "OrigCred ,                 " + Chr(13)
                    SQL = SQL + "CnpjSuc ,                  " + Chr(13)
                    SQL = SQL + "CodCred ,                  " + Chr(13)
                    SQL = SQL + "VlCredApu ,                " + Chr(13)
                    SQL = SQL + "VlCredExtApu ,             " + Chr(13)
                    SQL = SQL + "Vltotcredapu ,             " + Chr(13)
                    SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
                    SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
                    SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
                    SQL = SQL + "SDCReddispefd ,            " + Chr(13)
                    SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
                    SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
                    SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
                    SQL = SQL + "Vlcredtrans ,              " + Chr(13)
                    SQL = SQL + "Vlcredout ,                " + Chr(13)
                    SQL = SQL + "SlDCRedFim )               " + Chr(13)
                    SQL = SQL + "VALUES(                    " + Chr(13)
                    SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
                    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
                    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
                    SQL = SQL + "'01'                                    ," + Chr(13)
                    SQL = SQL + "''                                      ," + Chr(13)
                    SQL = SQL + MSqlStr(CodCredCalc) + "                 ," + Chr(13)
                    SQL = SQL + MSqlNum(VlSaldo) + "                      ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(VlCredDesc) + "                  ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = "INSERT INTO LivSpedPisCofins1500(" + Chr(13)
                    SQL = SQL + "Registro ,                 " + Chr(13)
                    SQL = SQL + "Empresa ,                  " + Chr(13)
                    SQL = SQL + "Data ,                     " + Chr(13)
                    SQL = SQL + "DataBaseCredito ,          " + Chr(13)
                    SQL = SQL + "OrigCred ,                 " + Chr(13)
                    SQL = SQL + "CnpjSuc ,                  " + Chr(13)
                    SQL = SQL + "CodCred ,                  " + Chr(13)
                    SQL = SQL + "VlCredApu ,                " + Chr(13)
                    SQL = SQL + "VlCredExtApu ,             " + Chr(13)
                    SQL = SQL + "Vltotcredapu ,             " + Chr(13)
                    SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
                    SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
                    SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
                    SQL = SQL + "SDCReddispefd ,            " + Chr(13)
                    SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
                    SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
                    SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
                    SQL = SQL + "Vlcredtrans ,              " + Chr(13)
                    SQL = SQL + "Vlcredout ,                " + Chr(13)
                    SQL = SQL + "SlDCRedFim )               " + Chr(13)
                    SQL = SQL + "VALUES(                    " + Chr(13)
                    SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
                    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
                    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
                    SQL = SQL + "'01'                                    ," + Chr(13)
                    SQL = SQL + "''                                      ," + Chr(13)
                    SQL = SQL + MSqlStr(CodCredCalc) + "                 ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
            TblConsApurar1100_1500.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    Set TblConsApurar1100_1500 = Nothing
End Sub


'''Private Sub Calcular()
'''    SQL = " SELECT  ROUND(SUM(BasePis*AliqPis/100),2) AS VlrDebitoPis, ROUND(SUM(BaseCofins*AliqCofins/100),2) AS VlrDebitoCofins" + Chr(13)
'''    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + Chr(13)
'''    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
'''    SQL = SQL + EmpresaBase + Chr(13)
'''    SQL = SQL + " AND   CstPis BETWEEN " + MSqlStr("01") + " AND " + MSqlStr("03")
'''    Set TblCons = AbreTabela.SqlSELECT(SQL)
'''    VlrDebitoPis = MVal(TblCons("VlrDebitoPis"))
'''    VlrDebitoCofins = MVal(TblCons("VlrDebitoCofins"))
'''    Set TblCons = Nothing
'''    '****************************************************************************************************************************
'''   SQL = " SELECT  ROUND(SUM(BasePis*AliqPis/100),2) AS VlrCreditoPis, ROUND(SUM(BaseCofins*AliqCofins/100),2) AS VlrCreditoCofins" + Chr(13)
'''   SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + Chr(13)
'''   SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
'''   SQL = SQL + EmpresaBase + Chr(13)
'''   SQL = SQL + " AND   CstPis BETWEEN " + MSqlStr("50") + " AND " + MSqlStr("66")
'''   Set TblCons = AbreTabela.SqlSELECT(SQL)
'''   VlrCreditoPis = MVal(TblCons("VlrCreditoPis"))
'''   VlrCreditoCofins = MVal(TblCons("VlrCreditoCofins"))
'''   Set TblCons = Nothing
'''    '****************************************************************************************************************************
'''    '********************************************* CREDITO ANTERIOR *************************************************************
'''    '****************************************************************************************************************************
'''    VlrCreditoPis = VlrCreditoPis + Ant_101Pis + Ant_201Pis
'''    VlrCreditoCofins = VlrCreditoCofins + Ant_101Cofins + Ant_201Cofins
'''    '****************************************************************************************************************************
'''    If VlrDebitoPis - VlrCreditoPis < 0 Then
'''        Indicador = "1"
'''    Else
'''        Indicador = "0"
'''    End If
'''    '****************************************************************************************************************************
'''    TotVlCred = 0
'''    TotVlCredDeb = 0
'''    Registro_M100
'''    Registro_M200
'''    Registro_M400
'''    TotVlCred = 0
'''    TotVlCredDeb = 0
'''    Registro_M500
'''    Registro_M600
'''    Registro_M800
'''End Sub
Private Sub CalcularM100()
    '****************************************************************************************************************************
    If Apurar1100_1500_Pis <= 0 Then Exit Sub
    '****************************************************************************************************************************
    Me.Caption = "Processando : CALCULAR M100 "
    LblMns.Caption = "M100-Ajuste de PisPasep": DoEvents
    '****************************************************************************************************************************
    SQL = "  SELECT DECODE((V.Total*V.Tributado),0,0.004,ROUND((VlTotContNcper-VlTotCredDesc)/(V.Total*V.Tributado),2)) AS V101," + Chr(13)
    SQL = SQL + "  DECODE((V.Total*V.NaoTributado),0,0.004,ROUND((VlTotContNcper-VlTotCredDesc)/(V.Total*V.NaoTributado),2)) AS V201" + Chr(13)
    SQL = SQL + "  FROM LivSpedPisCofinsM200 M," + Chr(13)
    SQL = SQL + "       (" + Chr(13)
    SQL = SQL + "         SELECT  SUM(RecBruncumtribmi) AS Tributado,SUM(RecBruncumntmi) AS NaoTributado,SUM(RecBruncumexp) AS Exportacao,SUM(RecBrucum) AS CuMulAtivo,SUM(RecBrutoTal) AS Total" + Chr(13)
    SQL = SQL + "         FROM LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + "         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "         AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "        ) V" + Chr(13)
    SQL = SQL + "  WHERE M.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "  AND   M.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    Set TblConsApurarRat = AbreTabela.SqlSELECT(SQL)
    V101 = TblConsApurarRat("V101")
    V201 = TblConsApurarRat("V201")
    Set TblConsApurarRat = Nothing
    '****************************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                SQL = SQL + " CodCred = " + MSqlStr(CodCredCalc) + "," + Chr(13)
                SQL = SQL + " VlCredApu = " + MSqlNum(SlDCRedFimCalc) + "," + Chr(13)
                If CodCredCalc = "101" Then
                   SQL = SQL + " VlcredDescEfd = " + MSqlNum(V101) + Chr(13)
                Else
                   SQL = SQL + " VlcredDescEfd = " + MSqlNum(V201) + Chr(13)
                End If
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
            '********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
            '********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
            '********************************************************************************************************************
            If VlrDebitoPis > VlrCreditoPis Then
                '****************************************************************************************************************
                SQL = "SELECT SldCredFim" + Chr(13)
                SQL = SQL + " FROM LivSpedPisCofins1100" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                Set TblConsSldCredFim = AbreTabela.SqlSELECT(SQL)
                SldCredFim = TblConsSldCredFim("SldCredFim")
                Set TblConsReg = Nothing
                '****************************************************************************************************************
                If SldCredFim > 0 Then
                    '************************************************************************************************************
                    If SldCredFim < (VlrDebitoPis - VlrCreditoPis) Then
                       VlCredDescEfd = SldCredFim
                    Else
                       VlCredDescEfd = (VlrDebitoPis - VlrCreditoPis)
                    End If
                    '************************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
                    SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDescEfd) + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
            SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
            '********************************************************************************************************************
    '****************************************************************************************************************************
'''    SQL = " SELECT * FROM LivSpedPisCofins1100" + Chr(13)
'''    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
'''    SQL = SQL + " AND   DataBaseCredito < " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
'''    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'''    SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
'''    '****************************************************************************************************************************
'''    Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
'''    If Not (TblCons1100.EOF) Then
'''        TblCons1100.MoveFirst
'''        While Not (TblCons1100.EOF)
'''            '********************************************************************************************************************
'''            VlCredApu = TblCons1100("VlCredApu")
'''            '********************************************************************************************************************
'''            SQL = " SELECT SUM(VlCred) AS VlCred FROM LivSpedPisCofinsM100" + Chr(13)
'''            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'''            SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
'''            SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1100("CodCred")) + Chr(13)
'''            Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
'''            VlCred_M100 = TblConsM100("VlCred")
'''            Set TblConsM100 = Nothing
'''            '********************************************************************************************************************
'''            VlCred = VlCredApu + VlCred_M100 - TblCons1100("VlcredDescEfd")
'''            '********************************************************************************************************************
'''            VlCredDisp = VlCred
'''            '********************************************************************************************************************
'''            VlCredDesc = VlCred_M100
'''            '********************************************************************************************************************
'''            SLDCRED = VlCred - VlCredDesc
'''            '********************************************************************************************************************
'''            If SLDCRED > 0 Then
'''                IndDescCred = "1"
'''            Else
'''                IndDescCred = "0"
'''            End If
'''            '********************************************************************************************************************
'''            SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
'''            SQL = SQL + " VlCred =  " + MSqlNum(VlCred) + "," + Chr(13)
'''            SQL = SQL + " VlCredDisp =  " + MSqlNum(VlCredDisp) + "," + Chr(13)
'''            SQL = SQL + " IndDescCred =  " + MSqlStr(IndDescCred) + "," + Chr(13)
'''            SQL = SQL + " VlCredDesc =  " + MSqlNum(VlCredDesc) + "," + Chr(13)
'''            SQL = SQL + " SldCred =  " + MSqlNum(SLDCRED) + " " + Chr(13)
'''            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'''            SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
'''            SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1100("CodCred")) + Chr(13)
'''            AbreTabela.SqlSELECT (SQL)
'''            '********************************************************************************************************************
'''            TblCons1100.MoveNext
'''        Wend
'''    End If
'''    Set TblCons1100 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub CalcularM200()
    If Apurar1100_1500_Pis <= 0 Then Exit Sub
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlTotCredDescAnt =  " + MSqlNum(Apurar1100_1500_Pis) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlTotContNcdev =  VlTotContNcper - VlTotCredDesc - VlTotCredDescAnt" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    'DARLAN 18/09/2017
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlTotContNcper =  0," + Chr(13)
    SQL = SQL + " VlTotCredDesc =  0," + Chr(13)
    SQL = SQL + " VlTotCredDescAnt =  0, " + Chr(13)
    SQL = SQL + " VlTotContNcdev =  0 " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   VlTotContNcdev < 0 "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlContNcRec =   VlTotContNcdev  - VlrEtnc - VlOutdednc" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlContCumRec =   VlTotContCumper -  VlrEtcum -   VlOutdeDCUm" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlTotContRec =  VlContNcRec + VlContCumRec" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
''''''''Private Sub Calcular1100_1500_Dupl()
''''''''    '****************************************************************************************************************************
''''''''    SQL = " SELECT *" + Chr(13)
''''''''    SQL = SQL + " FROM LivSpedPisCofins1100" + Chr(13)
''''''''    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''    SQL = SQL + " AND   (DataBaseCredito ,CodCred,Data)" + Chr(13)
''''''''    SQL = SQL + " IN (" + Chr(13)
''''''''    SQL = SQL + "     SELECT DataBaseCredito ,CodCred,MAX(Data) FROM LivSpedPisCofins1100" + Chr(13)
''''''''    SQL = SQL + "     WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''   'SQL = SQL + "     AND   Data <" + MsqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13) ' PEGAR SEMPRE O ULTIMO POIS NÃO VAI MAIS EXCLUIR REGISTROS ZERADOS
''''''''    SQL = SQL + "     AND   Data " + MSqlDatBt(MDataPri(MDataAnt(TblWorkEmp("Data"))), MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
''''''''    SQL = SQL + "     AND   (VlCredApu > 0" + Chr(13)
''''''''    SQL = SQL + "            OR" + Chr(13)
''''''''    SQL = SQL + "            (VlCredApu = 0" + Chr(13)
''''''''    SQL = SQL + "             AND" + Chr(13)
''''''''    SQL = SQL + "             SldCredFim = 0" + Chr(13)
''''''''    SQL = SQL + "            )" + Chr(13)
''''''''    SQL = SQL + "           )" + Chr(13)
''''''''    SQL = SQL + "     GROUP BY DataBaseCredito ,CodCred" + Chr(13)
''''''''    SQL = SQL + "    )" + Chr(13)
''''''''    SQL = SQL + " ORDER BY Registro" + Chr(13)
''''''''    Set TblLivSpedPisCofins1100Anterior = AbreTabela.SqlSELECT(SQL) 'QUICKACCESS
''''''''    If Not (TblLivSpedPisCofins1100Anterior.EOF) Then
''''''''        TblLivSpedPisCofins1100Anterior.MoveFirst
''''''''        While Not (TblLivSpedPisCofins1100Anterior.EOF)
''''''''1000
''''''''            '********************************************************************************************************************
''''''''            SQL = " SELECT * FROM LivSpedPisCofins1500" + Chr(13)
''''''''            SQL = SQL + " WHERE Registro = " + MSqlStr(TblLivSpedPisCofins1100Anterior("Registro")) + Chr(13)
''''''''            Set TblLivSpedPisCofins1500Anterior = AbreTabela.SqlSELECT(SQL)
''''''''            If TblLivSpedPisCofins1500Anterior.EOF Then
''''''''                Set TblLivSpedPisCofins1500Anterior = Nothing
''''''''                '****************************************************************************************************************
''''''''                SQL = " INSERT INTO LivSpedPisCofins1500 SELECT * FROM LivSpedPisCofins1100 WHERE Registro = " + MSqlStr(TblLivSpedPisCofins1100Anterior("Registro"))
''''''''                AbreTabela.SqlSELECT (SQL)
''''''''                '****************************************************************************************************************
''''''''                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''                SQL = SQL + " VlCredApu = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " VlCredExtApu = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " Vltotcredapu = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " VlcredDescPaant = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " Vlcredperpaant = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " VlcredDCOmppaant = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " SDCReddispefd = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " VlcredDescEfd = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " VlcredpeRefD = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " VlcredDCOmpefd = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " Vlcredtrans = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " Vlcredout = " + MSqlNum(0) + ","
''''''''                SQL = SQL + " SlDCRedFim = " + MSqlNum(0) + " "
''''''''                SQL = SQL + " WHERE Registro = " + MSqlStr(TblLivSpedPisCofins1100Anterior("Registro"))
''''''''                AbreTabela.SqlSELECT (SQL)
''''''''                '****************************************************************************************************************
''''''''                GoTo 1000
''''''''            End If
''''''''            '********************************************************************************************************************
''''''''            CodCred = TblLivSpedPisCofins1100Anterior("CodCred")
''''''''            '********************************************************************************************************************
''''''''            If CodCred = "101" Then
''''''''                Apurar1100_1500_Ant_101Pis = MVal(TblLivSpedPisCofins1100Anterior("SlDCRedFim"))
''''''''                Apurar1100_1500_Ant_101Cofins = MVal(TblLivSpedPisCofins1500Anterior("SlDCRedFim"))
''''''''            Else
''''''''                Apurar1100_1500_Ant_201Pis = MVal(TblLivSpedPisCofins1100Anterior("SlDCRedFim"))
''''''''                Apurar1100_1500_Ant_201Cofins = MVal(TblLivSpedPisCofins1500Anterior("SlDCRedFim"))
''''''''            End If
''''''''            '********************************************************************************************************************
''''''''            SQL = " SELECT * FROM LivSpedPisCofins1100" + Chr(13)
''''''''            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''            SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
''''''''            SQL = SQL + " AND   DataBaseCredito = " + MsqlDat(TblLivSpedPisCofins1100Anterior("DataBaseCredito")) + Chr(13)
''''''''            SQL = SQL + " AND   CodCred = " + MSqlStr(TblLivSpedPisCofins1100Anterior("CodCred")) + Chr(13)
''''''''            Set TblLivSpedPisCofins1100Atual = AbreTabela.SqlSELECT(SQL) 'QUICKACCESS
''''''''            If Not (TblLivSpedPisCofins1100Atual.EOF) Then
''''''''                '****************************************************************************************************************
''''''''                Registro = TblLivSpedPisCofins1100Atual("Registro")
''''''''                '****************************************************************************************************************
''''''''                SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''                SQL = SQL + " VlCredApu = " + MSqlNum(TblLivSpedPisCofins1100Anterior("SlDCRedFim")) + Chr(13)
''''''''                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                AbreTabela.SqlSELECT (SQL)
''''''''                '****************************************************************************************************************
''''''''                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''                SQL = SQL + " VlCredApu = " + MSqlNum(TblLivSpedPisCofins1500Anterior("SlDCRedFim")) + Chr(13)
''''''''                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                AbreTabela.SqlSELECT (SQL)
''''''''                '****************************************************************************************************************
''''''''            Else
''''''''                '****************************************************************************************************************
''''''''                SQL = "SELECT MAX(Registro) AS Registro" + Chr(13)
''''''''                SQL = SQL + " FROM (" + Chr(13)
''''''''                SQL = SQL + "       SELECT MAX(Registro) AS Registro FROM LivSpedPisCofins1100 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''                SQL = SQL + "       UNION" + Chr(13)
''''''''                SQL = SQL + "       SELECT MAX(Registro) AS Registro FROM LivSpedPisCofins1500 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''                SQL = SQL + "       )" + Chr(13)
''''''''                Set TblConsReg = AbreTabela.SqlSELECT(SQL)
''''''''                Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
''''''''                Set TblConsReg = Nothing
''''''''                '****************************************************************************************************************
''''''''                Registro = TblWorkEmp("Empresa") + Mid(Registro, 3)
''''''''                '****************************************************************************************************************
''''''''                SQL = "INSERT INTO LivSpedPisCofins1100(" + Chr(13)
''''''''                SQL = SQL + "Registro ,                 " + Chr(13)
''''''''                SQL = SQL + "Empresa ,                  " + Chr(13)
''''''''                SQL = SQL + "Data ,                     " + Chr(13)
''''''''                SQL = SQL + "DataBaseCredito ,          " + Chr(13)
''''''''                SQL = SQL + "OrigCred ,                 " + Chr(13)
''''''''                SQL = SQL + "CnpjSuc ,                  " + Chr(13)
''''''''                SQL = SQL + "CodCred ,                  " + Chr(13)
''''''''                SQL = SQL + "VlCredApu ,                " + Chr(13)
''''''''                SQL = SQL + "VlCredExtApu ,             " + Chr(13)
''''''''                SQL = SQL + "Vltotcredapu ,             " + Chr(13)
''''''''                SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
''''''''                SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
''''''''                SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
''''''''                SQL = SQL + "SDCReddispefd ,            " + Chr(13)
''''''''                SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
''''''''                SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
''''''''                SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
''''''''                SQL = SQL + "Vlcredtrans ,              " + Chr(13)
''''''''                SQL = SQL + "Vlcredout ,                " + Chr(13)
''''''''                SQL = SQL + "SlDCRedFim )               " + Chr(13)
''''''''                SQL = SQL + "VALUES(                    " + Chr(13)
''''''''                SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
''''''''                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
''''''''                SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                SQL = SQL + MsqlDat(TblLivSpedPisCofins1100Anterior("DataBaseCredito")) + "," + Chr(13)
''''''''                SQL = SQL + "'01'                                    ," + Chr(13)
''''''''                SQL = SQL + "''                                      ," + Chr(13)
''''''''                SQL = SQL + MSqlStr(TblLivSpedPisCofins1100Anterior("CodCred")) + "," + Chr(13)
''''''''                SQL = SQL + MSqlNum(TblLivSpedPisCofins1100Anterior("SlDCRedFim")) + " ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
''''''''                AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''                '****************************************************************************************************************
''''''''                SQL = "INSERT INTO LivSpedPisCofins1500(" + Chr(13)
''''''''                SQL = SQL + "Registro ,                 " + Chr(13)
''''''''                SQL = SQL + "Empresa ,                  " + Chr(13)
''''''''                SQL = SQL + "Data ,                     " + Chr(13)
''''''''                SQL = SQL + "DataBaseCredito ,          " + Chr(13)
''''''''                SQL = SQL + "OrigCred ,                 " + Chr(13)
''''''''                SQL = SQL + "CnpjSuc ,                  " + Chr(13)
''''''''                SQL = SQL + "CodCred ,                  " + Chr(13)
''''''''                SQL = SQL + "VlCredApu ,                " + Chr(13)
''''''''                SQL = SQL + "VlCredExtApu ,             " + Chr(13)
''''''''                SQL = SQL + "Vltotcredapu ,             " + Chr(13)
''''''''                SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
''''''''                SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
''''''''                SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
''''''''                SQL = SQL + "SDCReddispefd ,            " + Chr(13)
''''''''                SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
''''''''                SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
''''''''                SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
''''''''                SQL = SQL + "Vlcredtrans ,              " + Chr(13)
''''''''                SQL = SQL + "Vlcredout ,                " + Chr(13)
''''''''                SQL = SQL + "SlDCRedFim )               " + Chr(13)
''''''''                SQL = SQL + "VALUES(                    " + Chr(13)
''''''''                SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
''''''''                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
''''''''                SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                SQL = SQL + MsqlDat(TblLivSpedPisCofins1500Anterior("DataBaseCredito")) + "," + Chr(13)
''''''''                SQL = SQL + "'01'                                    ," + Chr(13)
''''''''                SQL = SQL + "''                                      ," + Chr(13)
''''''''                SQL = SQL + MSqlStr(TblLivSpedPisCofins1500Anterior("CodCred")) + "," + Chr(13)
''''''''                SQL = SQL + MSqlNum(TblLivSpedPisCofins1500Anterior("SlDCRedFim")) + " ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
''''''''                AbreTabela.SqlSELECT (SQL)
''''''''            End If
''''''''            '********************************************************************************************************************
''''''''            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''            SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
''''''''            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''            '********************************************************************************************************************
''''''''            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''            SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
''''''''            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''            '********************************************************************************************************************
''''''''            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''            SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
''''''''            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''            '********************************************************************************************************************
''''''''            If VlrDebitoPis > VlrCreditoPis Then
''''''''                '****************************************************************************************************************
''''''''                SldCredAnt = 0
''''''''                '****************************************************************************************************************
''''''''                If CodCred = "101" Then
''''''''                   SldCredAnt = Apurar1100_1500_Ant_101Pis
''''''''                Else
''''''''                   SldCredAnt = Apurar1100_1500_Ant_201Pis
''''''''                End If
''''''''                '****************************************************************************************************************
''''''''                If SldCredAnt > 0 Then
''''''''                    '************************************************************************************************************
''''''''                    If SldCredAnt < (VlrDebitoPis - VlrCreditoPis) Then
''''''''                        VlCredDescEfd = (VlrDebitoPis - VlrCreditoPis) - SldCredAnt
''''''''                        '********************************************************************************************************
''''''''                        SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''                        SQL = SQL + " SDCRedDispefd = " + MSqlNum((VlrDebitoPis - VlrCreditoPis)) + Chr(13)
''''''''                        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                        AbreTabela.SqlSELECT (SQL)
''''''''                        '********************************************************************************************************
''''''''                    Else
''''''''                        VlCredDescEfd = (VlrDebitoPis - VlrCreditoPis)
''''''''                    End If
''''''''                    '************************************************************************************************************
''''''''                    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''                    SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDescEfd) + Chr(13)
''''''''                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                    AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''                End If
''''''''                '****************************************************************************************************************
''''''''            End If
''''''''            '********************************************************************************************************************
''''''''            SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''            SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
''''''''            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''            '********************************************************************************************************************
''''''''            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''            SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
''''''''            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''            '********************************************************************************************************************
''''''''            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''            SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
''''''''            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''            AbreTabela.SqlSELECT (SQL)
''''''''            '********************************************************************************************************************
''''''''            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''            SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
''''''''            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''            '********************************************************************************************************************
''''''''            If VlrDebitoCofins > VlrCreditoCofins Then
''''''''                '****************************************************************************************************************
''''''''                SldCredAnt = 0
''''''''                '****************************************************************************************************************
''''''''                If CodCred = "101" Then
''''''''                   SldCredAnt = Apurar1100_1500_Ant_101Cofins
''''''''                Else
''''''''                   SldCredAnt = Apurar1100_1500_Ant_201Cofins
''''''''                End If
''''''''                '****************************************************************************************************************
''''''''                If SldCredAnt > 0 Then
''''''''                    '************************************************************************************************************
''''''''                    If SldCredFim < (VlrDebitoCofins - VlrCreditoCofins) Then
''''''''                        VlCredDescEfd = (VlrDebitoCofins - VlrCreditoCofins) - SldCredAnt
''''''''                        '********************************************************************************************************
''''''''                        SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''                        SQL = SQL + " SDCRedDispefd = " + MSqlNum((VlrDebitoCofins - VlrCreditoCofins)) + Chr(13)
''''''''                        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                        AbreTabela.SqlSELECT (SQL)
''''''''                        '********************************************************************************************************
''''''''                    Else
''''''''                        VlCredDescEfd = (VlrDebitoCofins - VlrCreditoCofins)
''''''''                    End If
''''''''                    '************************************************************************************************************
''''''''                    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''                    SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDescEfd) + Chr(13)
''''''''                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                    AbreTabela.SqlSELECT (SQL)
''''''''                End If
''''''''                '****************************************************************************************************************
''''''''            End If
''''''''            '********************************************************************************************************************
''''''''            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''            SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
''''''''            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''            AbreTabela.SqlSELECT (SQL)
''''''''            '********************************************************************************************************************
''''''''            Set TblLivSpedPisCofins1500Anterior = Nothing
''''''''            '********************************************************************************************************************
''''''''            Set TblLivSpedPisCofins1100Atual = Nothing
''''''''            '********************************************************************************************************************
''''''''            TblLivSpedPisCofins1100Anterior.MoveNext
''''''''        Wend
''''''''    Else
''''''''        If VlrCreditoPis > 0 And VlrDebitoPis = 0 Then
''''''''            '********************************************************************************************************************
''''''''            SQL = "DELETE LivSpedPisCofins1100" + Chr(13)
''''''''            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''            SQL = SQL + " AND Data = " + MsqlDat(MDataUlt(TblWorkEmp("Data")))
''''''''            AbreTabela.SqlSELECT (SQL)
''''''''            '********************************************************************************************************************
''''''''            SQL = "DELETE LivSpedPisCofins1500" + Chr(13)
''''''''            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''            SQL = SQL + " AND Data = " + MsqlDat(MDataUlt(TblWorkEmp("Data")))
''''''''            AbreTabela.SqlSELECT (SQL)
''''''''            '********************************************************************************************************************
''''''''            SQL = "SELECT CodCred" + Chr(13)
''''''''            SQL = SQL + " FROM LivSpedPisCofinsM100" + Chr(13)
''''''''            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''            SQL = SQL + " AND Data = " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
''''''''            SQL = SQL + " AND SlDCRed > 0 " + Chr(13)
''''''''            SQL = SQL + " ORDER BY CodCred"
''''''''            Set TblConsCodCred = AbreTabela.SqlSELECT(SQL)
''''''''            If Not (TblConsCodCred.EOF) Then
''''''''                TblConsCodCred.MoveFirst
''''''''                While Not (TblConsCodCred.EOF)
''''''''                    CodCred = TblConsCodCred("CodCred")
''''''''                    If CodCred = "201" Then
''''''''                        '********************************************************************************************************
''''''''                        SQL = " SELECT Registro FROM LivSpedPisCofins1100" + Chr(13)
''''''''                        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''                        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
''''''''                        SQL = SQL + " AND   CodCred = " + MSqlStr("101")
''''''''                        Set TblLivSpedPisCofins1100 = AbreTabela.SqlSELECT(SQL)
''''''''                        If TblLivSpedPisCofins1100.EOF Then
''''''''                            '****************************************************************************************************
''''''''                            SQL = "SELECT MAX(Registro) FROM LivSpedPisCofins1100 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
''''''''                            Set TblConsReg = AbreTabela.SqlSELECT(SQL)
''''''''                            Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
''''''''                            Set TblConsReg = Nothing
''''''''                            Registro = TblWorkEmp("Empresa") + Mid(Registro, 3)
''''''''                            '****************************************************************************************************
''''''''                            SQL = "INSERT INTO LivSpedPisCofins1100(" + Chr(13)
''''''''                            SQL = SQL + "Registro ,                 " + Chr(13)
''''''''                            SQL = SQL + "Empresa ,                  " + Chr(13)
''''''''                            SQL = SQL + "Data ,                     " + Chr(13)
''''''''                            SQL = SQL + "DataBaseCredito ,          " + Chr(13)
''''''''                            SQL = SQL + "OrigCred ,                 " + Chr(13)
''''''''                            SQL = SQL + "CnpjSuc ,                  " + Chr(13)
''''''''                            SQL = SQL + "CodCred ,                  " + Chr(13)
''''''''                            SQL = SQL + "VlCredApu ,                " + Chr(13)
''''''''                            SQL = SQL + "VlCredExtApu ,             " + Chr(13)
''''''''                            SQL = SQL + "Vltotcredapu ,             " + Chr(13)
''''''''                            SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
''''''''                            SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
''''''''                            SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
''''''''                            SQL = SQL + "SDCReddispefd ,            " + Chr(13)
''''''''                            SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
''''''''                            SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
''''''''                            SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
''''''''                            SQL = SQL + "Vlcredtrans ,              " + Chr(13)
''''''''                            SQL = SQL + "Vlcredout ,                " + Chr(13)
''''''''                            SQL = SQL + "SlDCRedFim )               " + Chr(13)
''''''''                            SQL = SQL + "VALUES(                    " + Chr(13)
''''''''                            SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
''''''''                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
''''''''                            SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                            SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                            SQL = SQL + "'01'                                    ," + Chr(13)
''''''''                            SQL = SQL + "''                                      ," + Chr(13)
''''''''                            SQL = SQL + MSqlStr("101") + "                       ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
''''''''                            AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''                            '****************************************************************************************************
''''''''                            SQL = "INSERT INTO LivSpedPisCofins1500(" + Chr(13)
''''''''                            SQL = SQL + "Registro ,                 " + Chr(13)
''''''''                            SQL = SQL + "Empresa ,                  " + Chr(13)
''''''''                            SQL = SQL + "Data ,                     " + Chr(13)
''''''''                            SQL = SQL + "DataBaseCredito ,          " + Chr(13)
''''''''                            SQL = SQL + "OrigCred ,                 " + Chr(13)
''''''''                            SQL = SQL + "CnpjSuc ,                  " + Chr(13)
''''''''                            SQL = SQL + "CodCred ,                  " + Chr(13)
''''''''                            SQL = SQL + "VlCredApu ,                " + Chr(13)
''''''''                            SQL = SQL + "VlCredExtApu ,             " + Chr(13)
''''''''                            SQL = SQL + "Vltotcredapu ,             " + Chr(13)
''''''''                            SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
''''''''                            SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
''''''''                            SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
''''''''                            SQL = SQL + "SDCReddispefd ,            " + Chr(13)
''''''''                            SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
''''''''                            SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
''''''''                            SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
''''''''                            SQL = SQL + "Vlcredtrans ,              " + Chr(13)
''''''''                            SQL = SQL + "Vlcredout ,                " + Chr(13)
''''''''                            SQL = SQL + "SlDCRedFim )               " + Chr(13)
''''''''                            SQL = SQL + "VALUES(                    " + Chr(13)
''''''''                            SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
''''''''                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
''''''''                            SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                            SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                            SQL = SQL + "'01'                                    ," + Chr(13)
''''''''                            SQL = SQL + "''                                      ," + Chr(13)
''''''''                            SQL = SQL + MSqlStr("101") + "                       ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                            SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
''''''''                            AbreTabela.SqlSELECT (SQL)
''''''''                        End If
''''''''                        Set TblLivSpedPisCofins1100 = Nothing
''''''''                    End If
''''''''                    '************************************************************************************************************
''''''''                    SQL = "SELECT MAX(Registro) AS Registro" + Chr(13)
''''''''                    SQL = SQL + " FROM (" + Chr(13)
''''''''                    SQL = SQL + "       SELECT MAX(Registro) AS Registro FROM LivSpedPisCofins1100 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''                    SQL = SQL + "       UNION" + Chr(13)
''''''''                    SQL = SQL + "       SELECT MAX(Registro) AS Registro FROM LivSpedPisCofins1500 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
''''''''                    SQL = SQL + "       )" + Chr(13)
''''''''                    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
''''''''                    Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
''''''''                    Set TblConsReg = Nothing
''''''''                    '************************************************************************************************************
''''''''                    Registro = TblWorkEmp("Empresa") + Mid(Registro, 3)
''''''''                    '************************************************************************************************************
''''''''                    SQL = "INSERT INTO LivSpedPisCofins1100(" + Chr(13)
''''''''                    SQL = SQL + "Registro ,                 " + Chr(13)
''''''''                    SQL = SQL + "Empresa ,                  " + Chr(13)
''''''''                    SQL = SQL + "Data ,                     " + Chr(13)
''''''''                    SQL = SQL + "DataBaseCredito ,          " + Chr(13)
''''''''                    SQL = SQL + "OrigCred ,                 " + Chr(13)
''''''''                    SQL = SQL + "CnpjSuc ,                  " + Chr(13)
''''''''                    SQL = SQL + "CodCred ,                  " + Chr(13)
''''''''                    SQL = SQL + "VlCredApu ,                " + Chr(13)
''''''''                    SQL = SQL + "VlCredExtApu ,             " + Chr(13)
''''''''                    SQL = SQL + "Vltotcredapu ,             " + Chr(13)
''''''''                    SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
''''''''                    SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
''''''''                    SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
''''''''                    SQL = SQL + "SDCReddispefd ,            " + Chr(13)
''''''''                    SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
''''''''                    SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
''''''''                    SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
''''''''                    SQL = SQL + "Vlcredtrans ,              " + Chr(13)
''''''''                    SQL = SQL + "Vlcredout ,                " + Chr(13)
''''''''                    SQL = SQL + "SlDCRedFim )               " + Chr(13)
''''''''                    SQL = SQL + "VALUES(                    " + Chr(13)
''''''''                    SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
''''''''                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
''''''''                    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                    SQL = SQL + "'01'                                    ," + Chr(13)
''''''''                    SQL = SQL + "''                                      ," + Chr(13)
''''''''                    SQL = SQL + MSqlStr(CodCred) + "                     ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(VlrCreditoPis) + "               ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(VlrCreditoPis) + "               ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
''''''''                    AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''                    '************************************************************************************************************
''''''''                    SQL = "INSERT INTO LivSpedPisCofins1500(" + Chr(13)
''''''''                    SQL = SQL + "Registro ,                 " + Chr(13)
''''''''                    SQL = SQL + "Empresa ,                  " + Chr(13)
''''''''                    SQL = SQL + "Data ,                     " + Chr(13)
''''''''                    SQL = SQL + "DataBaseCredito ,          " + Chr(13)
''''''''                    SQL = SQL + "OrigCred ,                 " + Chr(13)
''''''''                    SQL = SQL + "CnpjSuc ,                  " + Chr(13)
''''''''                    SQL = SQL + "CodCred ,                  " + Chr(13)
''''''''                    SQL = SQL + "VlCredApu ,                " + Chr(13)
''''''''                    SQL = SQL + "VlCredExtApu ,             " + Chr(13)
''''''''                    SQL = SQL + "Vltotcredapu ,             " + Chr(13)
''''''''                    SQL = SQL + "VlcredDescPaant ,          " + Chr(13)
''''''''                    SQL = SQL + "Vlcredperpaant ,           " + Chr(13)
''''''''                    SQL = SQL + "VlcredDCOmppaant ,         " + Chr(13)
''''''''                    SQL = SQL + "SDCReddispefd ,            " + Chr(13)
''''''''                    SQL = SQL + "VlcredDescEfd ,            " + Chr(13)
''''''''                    SQL = SQL + "VlcredpeRefD ,             " + Chr(13)
''''''''                    SQL = SQL + "VlcredDCOmpefd ,           " + Chr(13)
''''''''                    SQL = SQL + "Vlcredtrans ,              " + Chr(13)
''''''''                    SQL = SQL + "Vlcredout ,                " + Chr(13)
''''''''                    SQL = SQL + "SlDCRedFim )               " + Chr(13)
''''''''                    SQL = SQL + "VALUES(                    " + Chr(13)
''''''''                    SQL = SQL + MSqlStr(Registro) + "                    ," + Chr(13)
''''''''                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "       ," + Chr(13)
''''''''                    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                    SQL = SQL + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
''''''''                    SQL = SQL + "'01'                                    ," + Chr(13)
''''''''                    SQL = SQL + "''                                      ," + Chr(13)
''''''''                    SQL = SQL + MSqlStr(CodCred) + "                     ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(VlrCreditoCofins) + "            ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(VlrCreditoCofins) + "            ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           ," + Chr(13)
''''''''                    SQL = SQL + MSqlNum(0) + "                           )" + Chr(13)
''''''''                    AbreTabela.SqlSELECT (SQL)
''''''''                    '************************************************************************************************************
''''''''                    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''                    SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
''''''''                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                    AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''                    '************************************************************************************************************
''''''''                    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''                    SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
''''''''                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                    AbreTabela.SqlSELECT (SQL)
''''''''                    '************************************************************************************************************
''''''''                    SQL = " UPDATE LivSpedPisCofins1100 SET" + Chr(13)
''''''''                    SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
''''''''                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                    AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''                    '************************************************************************************************************
''''''''                    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''                    SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
''''''''                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                    AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''                    '************************************************************************************************************
''''''''                    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''                    SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
''''''''                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                    AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''                    '************************************************************************************************************
''''''''                    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
''''''''                    SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
''''''''                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
''''''''                    AbreTabela.SqlSELECT (SQL) 'QUICKACCESS
''''''''                    '************************************************************************************************************
''''''''                    TblConsCodCred.MoveNext
''''''''                Wend
''''''''            End If
''''''''        End If
''''''''    End If
''''''''    Set TblLivSpedPisCofins1100Anterior = Nothing
''''''''    '****************************************************************************************************************************
''''''''End Sub

Private Sub Calcular1500()
    '****************************************************************************************************************************
    Me.Caption = "Processando : CALCULAR 1500 "
    LblMns.Caption = "1500-Saldos de Cofins": DoEvents
    '****************************************************************************************************************************
     If Apurado1100_1500 = True Then
        '****************************************************************************************************************************
        SQL = "  SELECT DECODE((V.Total*V.Tributado),0,0.004,ROUND((VlTotContNcper-VlTotCredDesc)/(V.Total*V.Tributado),2)) AS V101," + Chr(13)
        SQL = SQL + "  DECODE((V.Total*V.NaoTributado),0,0.004,ROUND((VlTotContNcper-VlTotCredDesc)/(V.Total*V.NaoTributado),2)) AS V201" + Chr(13)
        SQL = SQL + "  FROM LivSpedPisCofinsM600 M," + Chr(13)
        SQL = SQL + "       (" + Chr(13)
        SQL = SQL + "         SELECT  SUM(RecBruncumtribmi) AS Tributado,SUM(RecBruncumntmi) AS NaoTributado,SUM(RecBruncumexp) AS Exportacao,SUM(RecBrucum) AS CuMulAtivo,SUM(RecBrutoTal) AS Total" + Chr(13)
        SQL = SQL + "         FROM LivSpedPisCofins0111" + Chr(13)
        SQL = SQL + "         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "         AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "        ) V" + Chr(13)
        SQL = SQL + "  WHERE M.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "  AND   M.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        Set TblConsApurarRat = AbreTabela.SqlSELECT(SQL)
        V101 = TblConsApurarRat("V101")
        V201 = TblConsApurarRat("V201")
        Set TblConsApurarRat = Nothing
        '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = " SELECT CodCred,SUM(VlCred-VlCredDesc) AS Apurar1100_1500_PisCalc,SUM(VlCred) AS VlCred,SUM(VlCredDesc) AS VlCredDesc FROM LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
'    SQL = SQL + " AND   VlCred-VlCredDesc > 0" + Chr(13)
'    If Apurado1100_1500 = False Then
'       SQL = SQL + " AND   SlDCRed > 0" + Chr(13)
'    End If
    SQL = SQL + " GROUP BY CodCred"
    Set TblConsApurar1100_1500 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsApurar1100_1500.EOF) Then
       TblConsApurar1100_1500.MoveFirst
       While Not (TblConsApurar1100_1500.EOF)
            '****************************************************************************************************************************
            Apurar1100_1500_PisCalc = TblConsApurar1100_1500("Apurar1100_1500_PisCalc")
            VlCred = TblConsApurar1100_1500("VlCred")
            VlCredDesc = TblConsApurar1100_1500("VlCredDesc")
            CodCredCalc = TblConsApurar1100_1500("CodCred")
            If Apurado1100_1500 = True Then
               If CodCredCalc = "101" Then
                  Apurar1100_1500_PisCalc = V101
               Else
                  Apurar1100_1500_PisCalc = V201
               End If
            End If
            '****************************************************************************************************************************
            '****************************************************************************************************************************
            If Apurar1100_1500_Pis >= 0 Then
                ' DARLAN 21/02/20217 - NAO USAR A DIFERENÇA E SIM VALOR DESCONTADO
'                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
'                SQL = SQL + " VlCredDescEfd =  " + MSqlNum(Apurar1100_1500_PisCalc) + Chr(13)
'                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
'                SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
'                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
'                AbreTabela.SqlSELECT (SQL)
               '********************************************************************************************************************
                 SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                 SQL = SQL + " VlCredApu = " + MSqlNum(VlCred) + "," + Chr(13)
                 SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc) + " " + Chr(13)
                 SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                 SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                 SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                 AbreTabela.SqlSELECT (SQL)
                 '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
                 SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                 SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                 SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                 AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
                 SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                 SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                 SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                 AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
                 SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                 SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                 SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                 AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " VlCredDescEfd =  " + MSqlNum(VlCredDesc) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " SldCredFim =  SdCredDispEfd - VlCredDescEfd - VlCredPerEfd - VlCredDCompEfd - VlCredTrans - VlCredOut" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " VlCredDescEfd =  " + MSqlNum(0) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " SELECT VlCred,VlCredDesc,CodCred FROM LivSpedPisCofinsM500"
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   SlDCRed > 0" + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    VlCred = TblCons("VlCred")
                    VlCredDesc = TblCons("VlCredDesc")
                    CodCred = TblCons("CodCred")
                Else
                    VlCred = 0
                    VlCredDesc = 0
                    CodCred = CodCredCalc
                End If
                Set TblCons = Nothing
                '************************************************************************************************************************
                SQL = " SELECT Registro FROM LivSpedPisCofins1500" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   DataBaseCredito = " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
                SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
                Set TblLivSpedPisCofins1500 = AbreTabela.SqlSELECT(SQL)
                If Not (TblLivSpedPisCofins1500.EOF) Then
                    '********************************************************************************************************************
                    Registro = TblLivSpedPisCofins1500("Registro")
                    '********************************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                    SQL = SQL + " CodCred = " + MSqlStr(CodCred) + "," + Chr(13)
                    SQL = SQL + " VlCredApu = " + MSqlNum(VlCred) + "," + Chr(13)
                    SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDesc) + " " + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                    AbreTabela.SqlSELECT (SQL)
                    '********************************************************************************************************************
                End If
                '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " SdCredDispEfd = Vltotcredapu - VlcredDescPaant - Vlcredperpaant - VlcredDCOmppaant" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
            End If
            '****************************************************************************************************************************
            TblConsApurar1100_1500.MoveNext
            '****************************************************************************************************************************
       Wend
    End If
    Set TblConsApurar1100_1500 = Nothing
End Sub
Private Sub CalcularM500()
    If Apurar1100_1500_Cofins <= 0 Then Exit Sub
    '****************************************************************************************************************************
    Me.Caption = "Processando : CALCULAR M500 "
    LblMns.Caption = "M500-Ajuste de Cofins": DoEvents
    '****************************************************************************************************************************
    SQL = "  SELECT DECODE((V.Total*V.Tributado),0,0.004,ROUND((VlTotContNcper-VlTotCredDesc)/(V.Total*V.Tributado),2)) AS V101," + Chr(13)
    SQL = SQL + "  DECODE((V.Total*V.NaoTributado),0,0.004,ROUND((VlTotContNcper-VlTotCredDesc)/(V.Total*V.NaoTributado),2)) AS V201" + Chr(13)
    SQL = SQL + "  FROM LivSpedPisCofinsM600 M," + Chr(13)
    SQL = SQL + "       (" + Chr(13)
    SQL = SQL + "         SELECT  SUM(RecBruncumtribmi) AS Tributado,SUM(RecBruncumntmi) AS NaoTributado,SUM(RecBruncumexp) AS Exportacao,SUM(RecBrucum) AS CuMulAtivo,SUM(RecBrutoTal) AS Total" + Chr(13)
    SQL = SQL + "         FROM LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + "         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "         AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "        ) V" + Chr(13)
    SQL = SQL + "  WHERE M.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "  AND   M.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    Set TblConsApurarRat = AbreTabela.SqlSELECT(SQL)
    V101 = TblConsApurarRat("V101")
    V201 = TblConsApurarRat("V201")
    Set TblConsApurarRat = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT CodCred,SlDCRedFim,DataBaseCredito FROM LivSpedPisCofins1500" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
   'SQL = SQL + " AND   Data < " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MDataAnt(TblWorkEmp("Data"))), MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
    SQL = SQL + " AND   DataBaseCredito IN (SELECT MIN(DataBaseCredito) FROM LivSpedPisCofins1500" + Chr(13)
    SQL = SQL + "                           WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                           AND   Data " + MSqlDatBt(MDataPri(MDataAnt(TblWorkEmp("Data"))), MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
    SQL = SQL + "                           AND   SlDCRedFim > 0 " + Chr(13)
    SQL = SQL + "                           )" + Chr(13)
    SQL = SQL + " AND   SlDCRedFim > 0 "
    '****************************************************************************************************************************
    Set TblConsApurar1100_1500 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsApurar1100_1500.EOF) Then
        TblConsApurar1100_1500.MoveFirst
        While Not (TblConsApurar1100_1500.EOF)
            '********************************************************************************************************************
            SlDCRedFimCalc = TblConsApurar1100_1500("SlDCRedFim")
            CodCredCalc = TblConsApurar1100_1500("CodCred")
            '********************************************************************************************************************
            SQL = " SELECT Registro FROM LivSpedPisCofins1500" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Data = " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND   DataBaseCredito = " + MsqlDat(TblConsApurar1100_1500("DataBaseCredito")) + Chr(13)
            SQL = SQL + " AND   CodCred = " + MSqlStr(CodCredCalc) + Chr(13)
            Set TblLivSpedPisCofins1500 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofins1500.EOF) Then
                '****************************************************************************************************************
                Registro = TblLivSpedPisCofins1500("Registro")
                '****************************************************************************************************************
                SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                SQL = SQL + " CodCred = " + MSqlStr(CodCredCalc) + "," + Chr(13)
                SQL = SQL + " VlCredApu = " + MSqlNum(SlDCRedFimCalc) + "," + Chr(13)
                If CodCredCalc = "101" Then
                   SQL = SQL + " VlcredDescEfd = " + MSqlNum(V101) + Chr(13)
                Else
                   SQL = SQL + " VlcredDescEfd = " + MSqlNum(V201) + Chr(13)
                End If
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
            Set TblConsApurar1500 = Nothing
            '********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
            SQL = SQL + " VlTotCredApu = VlCredApu + VlCredExtApu" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
            SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            If VlrDebitoPis > VlrCreditoPis Then
                '****************************************************************************************************************
                SQL = "SELECT SldCredFim" + Chr(13)
                SQL = SQL + " FROM LivSpedPisCofins1500" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                Set TblConsSldCredFim = AbreTabela.SqlSELECT(SQL)
                SldCredFim = TblConsSldCredFim("SldCredFim")
                Set TblConsReg = Nothing
                '****************************************************************************************************************
                If SldCredFim > 0 Then
                    '************************************************************************************************************
                    If SldCredFim < (VlrDebitoPis - VlrCreditoPis) Then
                       VlCredDescEfd = SldCredFim
                    Else
                       VlCredDescEfd = (VlrDebitoPis - VlrCreditoPis)
                    End If
                    '************************************************************************************************************
                    SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
                    SQL = SQL + " VlCredDescEfd = " + MSqlNum(VlCredDescEfd) + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                    AbreTabela.SqlSELECT (SQL)
                End If
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
            SQL = " UPDATE LivSpedPisCofins1500 SET" + Chr(13)
            SQL = SQL + " SldCredFim = SdCredDispEfd - VlcredDescEfd - VlcredpeRefD - VlcredDCOmpefd - Vlcredtrans - Vlcredout" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblConsApurar1100_1500.MoveNext
        Wend
    End If
    Set TblConsApurar1100_1500 = Nothing
    '****************************************************************************************************************************
'''    SQL = " SELECT * FROM LivSpedPisCofins1500" + Chr(13)
'''    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
'''    SQL = SQL + " AND   DataBaseCredito < " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + Chr(13)
'''    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'''    SQL = SQL + " AND   VlCredApu > 0" + Chr(13)
'''    '****************************************************************************************************************************
'''    Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
'''    If Not (TblCons1500.EOF) Then
'''        TblCons1500.MoveFirst
'''        While Not (TblCons1500.EOF)
'''            '********************************************************************************************************************
'''            VlCredApu = TblCons1500("VlCredApu")
'''            '********************************************************************************************************************
'''            SQL = " SELECT SUM(VlCred) AS VlCred FROM LivSpedPisCofinsM500" + Chr(13)
'''            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'''            SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
'''            SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1500("CodCred")) + Chr(13)
'''            Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
'''            VlCred_M500 = TblConsM500("VlCred")
'''            Set TblConsM500 = Nothing
'''            '********************************************************************************************************************
'''            VlCred = VlCredApu + VlCred_M500 - TblCons1500("VlcredDescEfd")
'''            '********************************************************************************************************************
'''            VlCredDisp = VlCred
'''            '********************************************************************************************************************
'''            VlCredDesc = VlCred_M500
'''            '********************************************************************************************************************
'''            SLDCRED = VlCred - VlCredDesc
'''            '********************************************************************************************************************
'''            If SLDCRED > 0 Then
'''                IndDescCred = "1"
'''            Else
'''                IndDescCred = "0"
'''            End If
'''            '********************************************************************************************************************
'''            SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
'''            SQL = SQL + " VlCred =  " + MSqlNum(VlCred) + "," + Chr(13)
'''            SQL = SQL + " VlCredDisp =  " + MSqlNum(VlCredDisp) + "," + Chr(13)
'''            SQL = SQL + " IndDescCred =  " + MSqlStr(IndDescCred) + "," + Chr(13)
'''            SQL = SQL + " VlCredDesc =  " + MSqlNum(VlCredDesc) + "," + Chr(13)
'''            SQL = SQL + " SldCred =  " + MSqlNum(SLDCRED) + " " + Chr(13)
'''            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'''            SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
'''            SQL = SQL + " AND   CodCred = " + MSqlStr(TblCons1500("CodCred")) + Chr(13)
'''            AbreTabela.SqlSELECT (SQL)
'''            '********************************************************************************************************************
'''            TblCons1500.MoveNext
'''        Wend
'''    End If
'''    Set TblCons1500 = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub CalcularM600()
    If Apurar1100_1500_Cofins <= 0 Then Exit Sub
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlTotCredDescAnt =  " + MSqlNum(Apurar1100_1500_Cofins) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlTotContNcdev =  VlTotContNcper - VlTotCredDesc - VlTotCredDescAnt" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    'DARLAN 18/09/2017
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlTotContNcper =  0," + Chr(13)
    SQL = SQL + " VlTotCredDesc =  0," + Chr(13)
    SQL = SQL + " VlTotCredDescAnt =  0, " + Chr(13)
    SQL = SQL + " VlTotContNcdev =  0 " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   VlTotContNcdev < 0 "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlContNcRec =   VlTotContNcdev  - VlrEtnc - VlOutdednc" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlContCumRec =   VlTotContCumper -  VlrEtcum -   VlOutdeDCUm" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlTotContRec =  VlContNcRec + VlContCumRec" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub Registro_M100()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M100 ****************************************************************
    '****************************************************************************************************************************
    Dim IndCodCredito As String
    Me.Caption = "Processando : REGISTRO M100 "
    LblMns.Caption = "M100-Credito de PisPasep": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM105" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  MAX(Registro) + 1 AS Registro FROM LivSpedPisCofinsM100" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = TblWorkEmp("Empresa") + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT  SUM(RecBruNcumTribMi) AS Tributado,SUM(RecBruNcumNtMi) AS NaoTributado,SUM(RecBruNcumExp) AS Exportacao,SUM(RecBruCum) AS Cumulativo,SUM(RecBruTotal) AS Total" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    Set TblConsM100 = AbreTabela.SqlSELECT(SQL)
    Tributado = MVal(TblConsM100("Tributado"))
    NaoTributado = MVal(TblConsM100("NaoTributado"))
    Exportacao = MVal(TblConsM100("Exportacao"))
    Cumulativo = MVal(TblConsM100("Cumulativo"))
    Total = MVal(TblConsM100("Total"))
    Set TblConsM100 = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M100 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
    SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
    SQL = SQL + " A.AliqPis AS AliqPis," + Chr(13)
    SQL = SQL + " SUM(A.BasePis) AS BasePis," + Chr(13)
    SQL = SQL + " SUM(A.Pis) AS Pis" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
    SQL = SQL + "      LivSpedPisCofinsClasCred C" + Chr(13)
    SQL = SQL + " WHERE A.CstPis=C.Cst" + Chr(13)
    SQL = SQL + " AND Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.AliqPis=C.Aliquota" + Chr(13)
    SQL = SQL + " AND   A.CstPis BETWEEN '50' AND '66'" + Chr(13)
    SQL = SQL + " AND   A.AliqPis > 0" + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND   A.Origem NOT IN ('C120')" + Chr(13)
    SQL = SQL + " AND   NOT EXISTS (SELECT 1 FROM " + TabLivSpedPisCofinsApur + " LV" + Chr(13)
    SQL = SQL + "                   WHERE LV.ORIGEM = 'C120'" + Chr(13)
    SQL = SQL + "                   AND Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + "                   AND LV.REGFISCAL = A.REGFISCAL) " + Chr(13)
    SQL = SQL + " AND   C.CodCred NOT IN ('108','208','308')" + Chr(13)
    SQL = SQL + " GROUP BY DECODE(A.Origem,'F800','1','0')," + Chr(13)
    SQL = SQL + " C.CodCred," + Chr(13)
    SQL = SQL + " A.AliqPis" + Chr(13)
    SQL = SQL + " UNION ALL" + Chr(13)
    SQL = SQL + " SELECT DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
    SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
    SQL = SQL + " A.AliqPis AS AliqPis," + Chr(13)
    SQL = SQL + " SUM(A.BasePis) AS BasePis," + Chr(13)
    SQL = SQL + " SUM(A.Pis) AS Pis" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
    SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
    SQL = SQL + " WHERE A.CstPis=C.Cst" + Chr(13)
    SQL = SQL + " AND Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.AliqPis=C.Aliquota" + Chr(13)
    SQL = SQL + " AND   A.CstPis BETWEEN '50' AND '66'" + Chr(13)
    SQL = SQL + " AND   A.AliqPis > 0" + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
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
            SQL = " SELECT NVL(A.BaseCred,'00') AS BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
            SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
            SQL = SQL + " A.AliqPis AS AliqPis," + Chr(13)
            SQL = SQL + " A.CstPis AS CstPis," + Chr(13)
            SQL = SQL + " SUM(A.BasePis) AS BasePis," + Chr(13)
            SQL = SQL + " ROUND(SUM(A.BasePis*A.AliqPis/100),2) AS Pis" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
            SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
            SQL = SQL + " WHERE A.CstPis = C.Cst" + Chr(13)
            SQL = SQL + " AND   A.AliqPis = C.Aliquota" + Chr(13)
            SQL = SQL + " AND Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstPis BETWEEN '50' AND '66'" + Chr(13)
            SQL = SQL + " AND   A.AliqPis > 0" + Chr(13)
            SQL = SQL + " AND   DECODE(A.Origem,'F800','1','0') = '0'" + Chr(13)
            SQL = SQL + " AND   C.CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
            SQL = SQL + " AND   A.AliqPis = " + MSqlNum(TblConsM100("AliqPis")) + Chr(13)
            SQL = SQL + EmpresaBase + Chr(13)
            SQL = SQL + " AND   C.CodCred NOT IN ('108','208','308')" + Chr(13)
            SQL = SQL + " AND   A.Origem NOT IN ('C120')" + Chr(13)
            SQL = SQL + " AND   NOT EXISTS (SELECT 1 FROM " + TabLivSpedPisCofinsApur + " LV" + Chr(13)
            SQL = SQL + "                   WHERE LV.ORIGEM = 'C120'" + Chr(13)
            SQL = SQL + "                   AND LV.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + "                   AND LV.REGFISCAL = A.REGFISCAL) " + Chr(13)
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
            SQL = SQL + " SUM(A.BasePis) AS BasePis," + Chr(13)
            SQL = SQL + " ROUND(SUM(A.BasePis*A.AliqPis/100),2) AS Pis" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
            SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
            SQL = SQL + " WHERE A.CstPis = C.Cst" + Chr(13)
            SQL = SQL + " AND   A.AliqPis = C.Aliquota" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstPis BETWEEN '50' AND '66'" + Chr(13)
            SQL = SQL + " AND   A.AliqPis > 0" + Chr(13)
            SQL = SQL + " AND   DECODE(A.Origem,'F800','1','0') = '0'" + Chr(13)
            SQL = SQL + " AND   C.CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
            SQL = SQL + " AND   A.AliqPis = " + MSqlNum(TblConsM100("AliqPis")) + Chr(13)
            SQL = SQL + EmpresaBase + Chr(13)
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
    If Total <> 0 Then
        If Left(TblConsM100("CodCred"), 1) = "1" Then
            VlBcPis = TblConsM100("BasePis") * Tributado / Total
        End If
        If Left(TblConsM100("CodCred"), 1) = "2" Then
            VlBcPis = TblConsM100("BasePis") * NaoTributado / Total
        End If
        If Left(TblConsM100("CodCred"), 1) = "3" Then
            VlBcPis = TblConsM100("BasePis") * Exportacao / Total
        End If
    Else
        VlBcPis = 0
    End If
    VlBcPis = Round(VlBcPis, 2)
    '****************************************************************************************************************************
    VlCred = Round(VlBcPis * TblConsM100("AliqPis") / 100, 2)
    TotVlCred = TotVlCred + VlCred
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlrCredPis) AS Total FROM LivSpedPisCofinsF800" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND CodCred = " + MSqlStr(TblConsM100("CodCred")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF800 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    VlCred = VlCred + TotalF800
    TotVlCred = TotVlCred + TotalF800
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
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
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
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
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
        If VlrDebitoPis - VlCred > 0 Then
            IndCodCredito = "0"
            SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)                         'IndDescCred
        Else
            SQL = SQL + MSqlStr(Indicador) + "," + Chr(13)
        End If
        If VlrDebitoPis - VlCred > 0 Then
            SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                'VlCredDesc
            Saldo = 0
            VlrDebitoPis = VlrDebitoPis - VlCred
            TotVlCredDeb = TotVlCredDeb + VlCred
        Else
            SQL = SQL + MSqlNum(VlrDebitoPis) + "," + Chr(13)                          'VlCredDesc
            Saldo = VlCred - VlrDebitoPis
            If VlrDebitoPis <> 0 Then
                TotVlCredDeb = TotVlCredDeb + VlrDebitoPis
            End If
            VlrDebitoPis = 0
        End If
        SQL = SQL + MSqlNum(Saldo) + ")" + Chr(13)                                     'SldCred
    End If
    AbreTabela.SqlSELECT (SQL)
    Return
M105:
    '****************************************************************************************************************************
    If Total <> 0 Then
        VlBcPisCum = Round(MVal(TblConsM105("BasePis")) / Total * Cumulativo, 2)
        VlBcPisNc = MVal(TblConsM105("BasePis")) - VlBcPisCum
        '************************************************************************************************************************
        If Left(TblConsM105("CodCred"), 1) = "1" Then
            VlBcPis = VlBcPisNc * Tributado / Total
        End If
        If Left(TblConsM105("CodCred"), 1) = "2" Then
            VlBcPis = VlBcPisNc * NaoTributado / Total
        End If
        If Left(TblConsM105("CodCred"), 1) = "3" Then
            VlBcPis = VlBcPisNc * Exportacao / Total
        End If
    Else
        VlBcPisCum = 0
        VlBcPisNc = 0
        VlBcPis = 0
    End If
    VlBcPis = Round(VlBcPis, 2)
    '****************************************************************************************************************************
    If TblConsM105("BaseCred") = "13" Then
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
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(MNull(TblConsM105("BaseCred"))) + "," + Chr(13)                   'NatBcCred
    SQL = SQL + MSqlStr(TblConsM105("CstPis")) + "," + Chr(13)                     'CstPis
    SQL = SQL + MSqlNum(TblConsM105("BasePis")) + "," + Chr(13)                    'VlBcPisTot
    SQL = SQL + MSqlNum(VlBcPisCum) + "," + Chr(13)                                'VlBcPisCum
    SQL = SQL + MSqlNum(VlBcPisNc) + "," + Chr(13)                                 'VlBcPisNc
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
    SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlBcPis = TblCons("VlBcPis")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If VlBcPis >= 0 Then
        SQL = " UPDATE LivSpedPisCofinsM100 SET" + Chr(13)
        SQL = SQL + " VlBcPis =  " + MSqlNum(VlBcPis) + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        SQL = " DELETE LivSpedPisCofinsM100" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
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
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM210" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  MAX(Registro) + 1 AS Registro FROM LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Registro,1,2) = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = TblWorkEmp("Empresa") + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M200 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Pis) AS Pis" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "        SELECT CodCont,AliqPis,SUM(BasePis) AS BasePis,ROUND(SUM(BasePis*AliqPis/100),2) AS Pis,SUM(Total) AS Total" + Chr(13)
    SQL = SQL + "        FROM " + TabLivSpedPisCofinsApur + "" + Chr(13)
    SQL = SQL + "        WHERE CstPis BETWEEN '01' AND '03'" + Chr(13)
    SQL = SQL + "        AND   Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + "        AND   CodCont IN('01','02','03','04','32','51','71')" + Chr(13)
    SQL = SQL + "        AND   AliqPis > 0" + Chr(13)
    SQL = SQL + "       " + EmpresaBase + Chr(13)
    SQL = SQL + "        GROUP BY CodCont,AliqPis" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    Set TblConsM200 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM200.EOF) Then
        TblConsM200.MoveFirst
        TotCredDescAnt = 0
        
       'SQL = " SELECT SUM(VlCredDescEfd) AS VlCredDescEfd FROM LivSpedPisCofins1100" + Chr(13)
       'SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
       'SQL = SQL + EmpresaBase
       'Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
       'TotCredDescAnt = IIf(IsNull(TblCons1100("VlCredDescEfd")), 0, TblCons1100("VlCredDescEfd"))
    
        
        SQL = " SELECT SUM(SlDCRedFim) AS VlCredDescEfd FROM LivSpedPisCofins1100" + Chr(13)
        SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(MDataAnt(TblWorkEmp("Data"))), MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
        SQL = SQL + EmpresaBase + Chr(13)
        SQL = SQL + " AND   SlDCRedFim > 0 " + Chr(13)
        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
        
        TotCredDescAnt = MVal(TblCons1100("VlCredDescEfd"))
        
        Set TblCons1100 = Nothing
    
        While Not (TblConsM200.EOF)
            GoSub M200
            '****************************************************************************************************************************
            '********************************************* REGISTRO M210 ****************************************************************
            '****************************************************************************************************************************
            SQL = " SELECT CodCont,AliqPis,SUM(BasePis) AS BasePis,ROUND(SUM(BasePis*AliqPis/100),2) AS Pis,SUM(Total) AS Total" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + Chr(13)
            SQL = SQL + " WHERE CstPis BETWEEN '01' AND '03'" + Chr(13)
            SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   CodCont IN('01','02','03','04','32','51','71')" + Chr(13)
            SQL = SQL + " AND   AliqPis > 0" + Chr(13)
            SQL = SQL + EmpresaBase + Chr(13)
            SQL = SQL + " GROUP BY CodCont,AliqPis" + Chr(13)
            SQL = SQL + " ORDER BY CodCont,AliqPis"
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
    Apurar1100_1500_Pis = MVal(TblConsM200("Pis")) - MVal(TotVlCred)
    Apurar1100_1500_BasePis = MVal(TblConsM200("Pis")) - MVal(TotVlCred) - MVal(TotCredDescAnt)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM LivSpedPisCofins1100" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataBaseCredito <> " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk(0) = 0 Then
        Apurar1100_1500_Pis = 0
        Apurar1100_1500_BasePis = 0
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    Registro = PFormat(Registro + 1, "##########")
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
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                   'Registro
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                      'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                         'Data
    If Presumido = False Then
        SQL = SQL + MSqlNum(TblConsM200("Pis")) + "," + Chr(13)                     'VlTotContNcper
    Else
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
    End If
    If Indicador = "0" Then
        SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                              'VlTotCredDesc
        SQL = SQL + MSqlNum(TotCredDescAnt) + "," + Chr(13)                         'VlTotCredDescAnt
        If Presumido = False Then
            If TblConsM200("Pis") - TotVlCred - TotCredDescAnt > 0 Then
               SQL = SQL + MSqlNum(TblConsM200("Pis") - TotVlCred - TotCredDescAnt) + "," + Chr(13) 'VlTotContNcDev
            Else
               SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlRetNc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlOutDedNc
        If Presumido = False Then
            If TblConsM200("Pis") - TotVlCred - TotCredDescAnt > 0 Then
               SQL = SQL + MSqlNum(TblConsM200("Pis") - TotVlCred - TotCredDescAnt - 0 - 0) + "," + Chr(13) 'VlContNcCred
            Else
               SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
        End If
        If Presumido = False Then
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                 'VlTotContCumPer
        Else
            SQL = SQL + MSqlNum(TblConsM200("Pis")) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlRetCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlOutDedCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlContCumRec
        SQL = SQL + MSqlNum(TblConsM200("Pis") - TotVlCred - TotCredDescAnt - 0 - 0) + ")"       'VlTotContRec
    Else
        If TotVlCredDeb > 0 Then
            If TblConsM200("Pis") - TotVlCredDeb - TotCredDescAnt < 0 Then
               TotCredDescAnt = 0
            End If
            SQL = SQL + MSqlNum(TotVlCredDeb) + "," + Chr(13)                       'VlTotCredDesc
            SQL = SQL + MSqlNum(TotCredDescAnt) + "," + Chr(13)                     'VlTotCredDescAnt
            If Presumido = False Then
                SQL = SQL + MSqlNum(TblConsM200("Pis") - TotVlCredDeb - TotCredDescAnt) + "," + Chr(13) 'VlTotContNcDev
            Else
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                          'VlTotCredDesc
            SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                          'VlTotCredDescAnt
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                  'VlTotContNcDev
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlRetNc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlOutDedNc
        If TotVlCredDeb > 0 Then
            If Presumido = False Then
                SQL = SQL + MSqlNum(TblConsM200("Pis") - TotVlCredDeb - TotCredDescAnt - 0 - 0) + "," + Chr(13) 'VlContNcRec
            Else
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                  'VlContNcRec
        End If
        If Presumido = False Then
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                  'VlTotContCumPer
        Else
            SQL = SQL + MSqlNum(TblConsM200("Pis")) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlRetCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlOutDedCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                      'VlContCumRec
        SQL = SQL + MSqlNum(0) + ")"                                                'VlTotContRec
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlRDedPis) AS Total" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND IndNatDed = '0'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF700 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    If TotalF700 <> 0 Then
        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
        SQL = SQL + " VlOutDedNc =  " + MSqlNum(TotalF700) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlRDedPis) AS Total" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND IndNatDed = '1'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF700 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    If TotalF700 <> 0 Then
        SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
        SQL = SQL + " VlOutDedCum =  " + MSqlNum(TotalF700) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlContNcRec = VlTotContNcDev - VlRetNc - VlOutDedNc "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlContCumRec = VlTotContCumPer - VlRetCum - VlOutDedCum "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM200 SET" + Chr(13)
    SQL = SQL + " VlTotContRec = VlContNcRec + VlContCumRec "
    AbreTabela.SqlSELECT (SQL)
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
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM210("CodCont")) + "," + Chr(13)                    'CodCont
    SQL = SQL + MSqlNum(TblConsM210("Total")) + "," + Chr(13)                      'VlRecBrt
    SQL = SQL + MSqlNum(TblConsM210("BasePis")) + "," + Chr(13)                    'VlBcCont
    SQL = SQL + MSqlNum(TblConsM210("AliqPis")) + "," + Chr(13)                    'AliqPis
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcPis
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'AliqPisQuant
    SQL = SQL + MSqlNum(TblConsM210("Pis")) + "," + Chr(13)                        'VlContApur
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusAcres
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusReduc
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'VlContDifer
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'VlContDiferAnt
    SQL = SQL + MSqlNum(TblConsM210("Pis")) + ")"                                  'VlContPer
    AbreTabela.SqlSELECT (SQL)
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
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM410" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  MAX(Registro) + 1 AS Registro FROM LivSpedPisCofinsM400" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Registro,1,2) = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = TblWorkEmp("Empresa") + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M400 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT A.CstPis,B.Descricao,SUM(A.Total) AS Total" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A,LivStributariaPisCofins B" + Chr(13)
    SQL = SQL + " WHERE A.CstPis BETWEEN '04' AND '09'" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.CstPis = B.Codigo" + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " GROUP BY A.CstPis,B.Descricao" + Chr(13)
    SQL = SQL + " ORDER BY A.CstPis,B.Descricao"
    Set TblConsM400 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM400.EOF) Then
        TblConsM400.MoveFirst
        While Not (TblConsM400.EOF)
            GoSub M400
            '****************************************************************************************************************************
            '********************************************* REGISTRO M410 ****************************************************************
            '****************************************************************************************************************************
            SQL = " SELECT A.NatRec,A.CstPis,B.Descricao,SUM(A.Total) AS Total" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A,LivStributariaPisCofins B" + Chr(13)
            SQL = SQL + " WHERE A.CstPis BETWEEN '04' AND '49'" + Chr(13)
            SQL = SQL + " AND   A.CstPis = B.Codigo" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstPis = " + MSqlStr(TblConsM400("CstPis")) + Chr(13)
            SQL = SQL + EmpresaBase + Chr(13)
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
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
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
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM410("NatRec")) + "," + Chr(13)                     'NatRec
    SQL = SQL + MSqlNum(TblConsM410("Total")) + "," + Chr(13)                      'VlRec
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'CodCta
    SQL = SQL + MSqlStr(TblConsM410("Descricao")) + ")" + Chr(13)                  'DescCompl
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
Private Sub Registro_M500()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M500 ****************************************************************
    '****************************************************************************************************************************
    Dim IndCodCredito As String

    Me.Caption = "Processando : REGISTRO M500 "
    LblMns.Caption = "M500-Credito de Cofins": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM505" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  MAX(Registro) + 1 AS Registro FROM LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Registro,1,2) = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = TblWorkEmp("Empresa") + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT  SUM(RecBruNcumTribMi) AS Tributado,SUM(RecBruNcumNtMi) AS NaoTributado,SUM(RecBruNcumExp) AS Exportacao,SUM(RecBruCum) AS Cumulativo,SUM(RecBruTotal) AS Total" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsM500 = AbreTabela.SqlSELECT(SQL)
    Tributado = MVal(TblConsM500("Tributado"))
    NaoTributado = MVal(TblConsM500("NaoTributado"))
    Exportacao = MVal(TblConsM500("Exportacao"))
    Cumulativo = MVal(TblConsM500("Cumulativo"))
    Total = MVal(TblConsM500("Total"))
    Set TblConsM500 = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M500 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
    SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
    SQL = SQL + " A.AliqCofins AS AliqCofins," + Chr(13)
    SQL = SQL + " SUM(A.BaseCofins) AS BaseCofins," + Chr(13)
    SQL = SQL + " SUM(A.Cofins) AS Cofins" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
    SQL = SQL + "      LivSpedPisCofinsClasCred C" + Chr(13)
    SQL = SQL + " WHERE A.CstCofins=C.Cst" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.AliqCofins=C.Aliquota" + Chr(13)
    SQL = SQL + " AND   A.CstCofins BETWEEN '50' AND '66'" + Chr(13)
    SQL = SQL + " AND   A.AliqCofins > 0" + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND   A.Origem NOT IN ('C120')" + Chr(13)
    SQL = SQL + " AND   NOT EXISTS (SELECT 1 FROM " + TabLivSpedPisCofinsApur + " LV" + Chr(13)
    SQL = SQL + "                   WHERE LV.ORIGEM = 'C120'" + Chr(13)
    SQL = SQL + "                   AND LV.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + "                   AND LV.REGFISCAL = A.REGFISCAL) " + Chr(13)
    SQL = SQL + " AND   C.CodCred NOT IN ('108','208','308')" + Chr(13)
    SQL = SQL + " GROUP BY DECODE(A.Origem,'F800','1','0')," + Chr(13)
    SQL = SQL + " C.CodCred," + Chr(13)
    SQL = SQL + " A.AliqCofins" + Chr(13)
    SQL = SQL + " UNION ALL" + Chr(13)
    SQL = SQL + " SELECT DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
    SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
    SQL = SQL + " A.AliqCofins AS AliqCofins," + Chr(13)
    SQL = SQL + " SUM(A.BaseCofins) AS BaseCofins," + Chr(13)
    SQL = SQL + " SUM(A.Cofins) AS Cofins" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
    SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
    SQL = SQL + " WHERE A.CstCofins=C.Cst" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.AliqCofins=C.Aliquota" + Chr(13)
    SQL = SQL + " AND   A.CstCofins BETWEEN '50' AND '66'" + Chr(13)
    SQL = SQL + " AND   A.AliqCofins > 0" + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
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
            '****************************************************************************************************************************
            '********************************************* REGISTRO M505 ****************************************************************
            '****************************************************************************************************************************
            SQL = " SELECT NVL(A.BaseCred,'00') AS BaseCred," + Chr(13)
            SQL = SQL + " DECODE(A.Origem,'F800','1','0') AS IndCredOri," + Chr(13)
            SQL = SQL + " C.CodCred AS CodCred," + Chr(13)
            SQL = SQL + " A.AliqCofins AS AliqCofins," + Chr(13)
            SQL = SQL + " A.CstCofins AS CstCofins," + Chr(13)
            SQL = SQL + " SUM(A.BaseCofins) AS BaseCofins," + Chr(13)
            SQL = SQL + " ROUND(SUM(A.BaseCofins*A.AliqCofins/100),2) AS Cofins" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
            SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
            SQL = SQL + " WHERE A.CstCofins = C.Cst" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.AliqCofins = C.Aliquota" + Chr(13)
            SQL = SQL + " AND   A.CstCofins BETWEEN '50' AND '66'" + Chr(13)
            SQL = SQL + " AND   A.AliqCofins > 0" + Chr(13)
            SQL = SQL + " AND   DECODE(A.Origem,'F800','1','0') = '0'" + Chr(13)
            SQL = SQL + " AND   C.CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
            SQL = SQL + " AND   A.AliqCofins = " + MSqlNum(TblConsM500("AliqCofins")) + Chr(13)
            SQL = SQL + EmpresaBase + Chr(13)
            SQL = SQL + " AND   C.CodCred NOT IN ('108','208','308')" + Chr(13)
            SQL = SQL + " AND   A.Origem NOT IN ('C120')" + Chr(13)
            SQL = SQL + " AND   NOT EXISTS (SELECT 1 FROM " + TabLivSpedPisCofinsApur + " LV" + Chr(13)
            SQL = SQL + "                   WHERE LV.ORIGEM = 'C120'" + Chr(13)
            SQL = SQL + "                   AND LV.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + "                   AND LV.REGFISCAL = A.REGFISCAL) " + Chr(13)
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
            SQL = SQL + " SUM(A.BaseCofins) AS BaseCofins," + Chr(13)
            SQL = SQL + " ROUND(SUM(A.BaseCofins*A.AliqCofins/100),2) AS Cofins" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A," + Chr(13)
            SQL = SQL + " LivSpedPisCofinsClasCred C" + Chr(13)
            SQL = SQL + " WHERE A.CstCofins = C.Cst" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.AliqCofins = C.Aliquota" + Chr(13)
            SQL = SQL + " AND   A.CstCofins BETWEEN '50' AND '66'" + Chr(13)
            SQL = SQL + " AND   A.AliqCofins > 0" + Chr(13)
            SQL = SQL + " AND   DECODE(A.Origem,'F800','1','0') = '0'" + Chr(13)
            SQL = SQL + " AND   C.CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
            SQL = SQL + " AND   A.AliqCofins = " + MSqlNum(TblConsM500("AliqCofins")) + Chr(13)
            SQL = SQL + EmpresaBase + Chr(13)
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
            '*******************************************************************************************************************
            If Not (TblConsM505.EOF) Then
                TblConsM505.MoveFirst
                While Not (TblConsM505.EOF)
                    GoSub M505
                    TblConsM505.MoveNext
                Wend
            End If
            Set TblConsM505 = Nothing
            '*******************************************************************************************************************
            TblConsM500.MoveNext
        Wend
    End If
    Set TblConsM500 = Nothing
    Exit Sub
M500:
    '****************************************************************************************************************************
    Registro = PFormat(Registro + 1, "##########")
    '****************************************************************************************************************************
    If Total <> 0 Then
        If Left(TblConsM500("CodCred"), 1) = "1" Then
           VlBcCofins = TblConsM500("BaseCofins") * Tributado / Total
        End If
        If Left(TblConsM500("CodCred"), 1) = "2" Then
           VlBcCofins = TblConsM500("BaseCofins") * NaoTributado / Total
        End If
        If Left(TblConsM500("CodCred"), 1) = "3" Then
           VlBcCofins = TblConsM500("BaseCofins") * Exportacao / Total
        End If
    Else
        VlBcCofins = 0
    End If
    VlBcCofins = Round(VlBcCofins, 2)
    '****************************************************************************************************************************
    VlCred = Round(VlBcCofins * TblConsM500("AliqCofins") / 100, 2)
    TotVlCred = TotVlCred + VlCred
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlrCredCofins) AS Total FROM LivSpedPisCofinsF800" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND CodCred = " + MSqlStr(TblConsM500("CodCred")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF800 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    VlCred = VlCred + TotalF800
    TotVlCred = TotVlCred + TotalF800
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
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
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
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
        SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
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
        If VlrDebitoCofins - VlCred > 0 Then
            IndCodCredito = "0"
            SQL = SQL + MSqlStr(IndCodCredito) + "," + Chr(13)
        Else
            SQL = SQL + MSqlStr(Indicador) + "," + Chr(13)                             'IndDescCred
        End If
        If VlrDebitoCofins - VlCred > 0 Then
            SQL = SQL + MSqlNum(VlCred) + "," + Chr(13)                                'VlCredDesc
            Saldo = 0
            VlrDebitoCofins = VlrDebitoCofins - VlCred
            TotVlCredDeb = TotVlCredDeb + VlCred
        Else
            SQL = SQL + MSqlNum(VlrDebitoCofins) + "," + Chr(13)                       'VlCredDesc
            Saldo = VlCred - VlrDebitoCofins
            If VlrDebitoCofins <> 0 Then
                TotVlCredDeb = TotVlCredDeb + VlrDebitoCofins
            End If
            VlrDebitoCofins = 0
        End If
        SQL = SQL + MSqlNum(Saldo) + ")" + Chr(13)                                     'SldCred
    End If
    AbreTabela.SqlSELECT (SQL)
   Return
M505:
    If Total <> 0 Then
        '****************************************************************************************************************************
        VlBcCofinsCum = Round(MVal(TblConsM505("BaseCofins")) / Total * Cumulativo, 2)
        VlBcCofinsNc = MVal(TblConsM505("BaseCofins")) - VlBcCofinsCum
        '****************************************************************************************************************************
        If Left(TblConsM505("CodCred"), 1) = "1" Then
           VlBcCofins = VlBcCofinsNc * Tributado / Total
        End If
        If Left(TblConsM505("CodCred"), 1) = "2" Then
           VlBcCofins = VlBcCofinsNc * NaoTributado / Total
        End If
        If Left(TblConsM505("CodCred"), 1) = "3" Then
           VlBcCofins = VlBcCofinsNc * Exportacao / Total
        End If
    Else
        VlBcCofinsCum = 0
        VlBcCofinsNc = 0
        VlBcCofins = 0
    End If
    VlBcCofins = Round(VlBcCofins, 2)
    '****************************************************************************************************************************
    If TblConsM505("BaseCred") = "13" Then
        SQL = " SELECT Nome FROM LivSPedPisCofinsBaseCalc WHERE Codigo = '13'"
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
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(MNull(TblConsM505("BaseCred"))) + "," + Chr(13)                   'NatBcCred
    SQL = SQL + MSqlStr(TblConsM505("CstCofins")) + "," + Chr(13)                  'CstCofins
    SQL = SQL + MSqlNum(TblConsM505("BaseCofins")) + "," + Chr(13)                 'VlBcCofinsTot
    SQL = SQL + MSqlNum(VlBcCofinsCum) + "," + Chr(13)                             'VlBcCofinsCum
    SQL = SQL + MSqlNum(VlBcCofinsNc) + "," + Chr(13)                              'VlBcCofinsNc
    SQL = SQL + MSqlNum(VlBcCofins) + "," + Chr(13)                                'VlBcCofins
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcCofinsTot
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcCofins
    SQL = SQL + MSqlStr(Left(DescCred, 60)) + ")" + Chr(13)                        'DescCred
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlBcCofins) AS VlBcCofins FROM LivSpedPisCofinsM505" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
    SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlBcCofins = TblCons("VlBcCofins")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If VlBcCofins >= 0 Then
        SQL = " UPDATE LivSpedPisCofinsM500 SET" + Chr(13)
        SQL = SQL + " VlBcCofins =  " + MSqlNum(VlBcCofins) + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        SQL = " DELETE LivSpedPisCofinsM500" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        SQL = SQL + " AND   TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Return
End Sub
Private Sub Registro_M600()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M600 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M600 "
    LblMns.Caption = "M600-Debito de Cofins": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM610" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  MAX(Registro) + 1 AS Registro FROM LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Registro,1,2) = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = TblWorkEmp("Empresa") + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M600 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Cofins) AS Cofins" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "        SELECT CodCont,AliqCofins,SUM(BaseCofins) AS BaseCofins,ROUND(SUM(BaseCofins*AliqCofins/100),2) AS Cofins,SUM(Total) AS Total" + Chr(13)
    SQL = SQL + "        FROM " + TabLivSpedPisCofinsApur + "" + Chr(13)
    SQL = SQL + "        WHERE CstCofins BETWEEN '01' AND '03'" + Chr(13)
    SQL = SQL + "        AND   Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + "        AND   CodCont IN('01','02','03','04','32','51','71')" + Chr(13)
    SQL = SQL + "        AND   AliqCofins > 0" + Chr(13)
    SQL = SQL + "       " + EmpresaBase + Chr(13)
    SQL = SQL + "        GROUP BY CodCont,AliqCofins" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    Set TblConsM600 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM600.EOF) Then
        TblConsM600.MoveFirst
        TotCredDescAnt = 0
       'SQL = " SELECT SUM(VlCredDescEfd) AS VlCredDescEfd FROM LivSpedPisCofins1500" + Chr(13)
       'SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
       'SQL = SQL + EmpresaBase
       'Set TblCons1500 = AbreTabela.SqlSELECT(SQL)
       'TotCredDescAnt = IIf(IsNull(TblCons1500("VlCredDescEfd")), 0, TblCons1500("VlCredDescEfd"))
        
        
        SQL = " SELECT SUM(SlDCRedFim) AS VlCredDescEfd FROM LivSpedPisCofins1500" + Chr(13)
        SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(MDataAnt(TblWorkEmp("Data"))), MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
        SQL = SQL + EmpresaBase + Chr(13)
        SQL = SQL + " AND   SlDCRedFim > 0 " + Chr(13)
        Set TblCons1100 = AbreTabela.SqlSELECT(SQL)
        TotCredDescAnt = MVal(TblCons1100("VlCredDescEfd"))
        Set TblCons1100 = Nothing
        
        While Not (TblConsM600.EOF)
            GoSub M600
            '********************************************************************************************************************
            '************************************* REGISTRO M610 ****************************************************************
            '********************************************************************************************************************
            SQL = " SELECT CodCont,AliqCofins,SUM(BaseCofins) AS BaseCofins,ROUND(SUM(BaseCofins*AliqCofins/100),2) AS Cofins,SUM(Total) AS Total" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + Chr(13)
            SQL = SQL + " WHERE CstCofins BETWEEN '01' AND '03'" + Chr(13)
            SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   CodCont IN('01','02','03','04','32','51','71')" + Chr(13)
            SQL = SQL + " AND   AliqCofins > 0" + Chr(13)
            SQL = SQL + EmpresaBase
            SQL = SQL + " GROUP BY CodCont,AliqCofins" + Chr(13)
            SQL = SQL + " ORDER BY CodCont,AliqCofins"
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
    Apurar1100_1500_Cofins = MVal(TblConsM600("Cofins")) - MVal(TotVlCred)
    Apurar1100_1500_BaseCofins = MVal(TblConsM600("Cofins")) - MVal(TotVlCred) - MVal(TotCredDescAnt)
    '****************************************************************************************************************************
    If Apurar1100_1500_Cofins < 0 Then Apurar1100_1500_Cofins = 0  'DAR ATENÇÃO AQUI
    If Apurar1100_1500_BaseCofins < 0 Then Apurar1100_1500_BaseCofins = 0
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM LivSpedPisCofins1500" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataBaseCredito <> " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk(0) = 0 Then
        Apurar1100_1500_Cofins = 0
        Apurar1100_1500_BaseCofins = 0
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    Registro = PFormat(Registro + 1, "##########")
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
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                      'Registro
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                         'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                            'Data
    If Presumido = False Then
        SQL = SQL + MSqlNum(TblConsM600("Cofins")) + "," + Chr(13)                     'VlTotContNcper
    Else
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
    End If
    If Indicador = "0" Then
        SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                                 'VlTotCredDesc
        SQL = SQL + MSqlNum(TotCredDescAnt) + "," + Chr(13)                            'VlTotCredDescAnt
        If Presumido = False Then
            If TblConsM600("Cofins") - TotVlCred - TotCredDescAnt > 0 Then
               SQL = SQL + MSqlNum(TblConsM600("Cofins") - TotVlCred - TotCredDescAnt) + "," + Chr(13) 'VlTotContNcDev
            Else
               SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlRetNc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlOutDedNc
        If Presumido = False Then
            If TblConsM600("Cofins") - TotVlCred - TotCredDescAnt > 0 Then
               SQL = SQL + MSqlNum(TblConsM600("Cofins") - TotVlCred - TotCredDescAnt - 0 - 0) + "," + Chr(13) 'VlContNcRec
            Else
               SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
        End If
        If Presumido = False Then
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                     'VlTotContCumPer
        Else
            SQL = SQL + MSqlNum(TblConsM600("Cofins")) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlRetCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlOutDedCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlContCumRec
        If Presumido = False Then
            SQL = SQL + MSqlNum(TblConsM600("Cofins") - TotVlCred - TotCredDescAnt - 0 - 0) + ")"   'VlTotContRec
        Else
            SQL = SQL + MSqlNum(0) + ")"
        End If
    Else
        If TotVlCredDeb > 0 Then
            If TblConsM600("Cofins") - TotVlCredDeb - TotCredDescAnt < 0 Then
               TotCredDescAnt = 0
            End If
            SQL = SQL + MSqlNum(TotVlCredDeb) + "," + Chr(13)                          'VlTotCredDesc
            SQL = SQL + MSqlNum(TotCredDescAnt) + "," + Chr(13)                        'VlTotCredDescAnt
            If Presumido = False Then
                SQL = SQL + MSqlNum(TblConsM600("Cofins") - TotVlCredDeb - TotCredDescAnt) + "," + Chr(13) 'VlTotContNcDev
            Else
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                             'VlTotCredDesc
            SQL = SQL + MSqlNum(TotVlCred) + "," + Chr(13)                             'VlTotCredDescAnt
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                     'VlTotContNcDev
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlRetNc
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlOutDedNc
        If TotVlCredDeb > 0 Then
            If Presumido = False Then
                SQL = SQL + MSqlNum(TblConsM600("Cofins") - TotVlCredDeb - TotCredDescAnt - 0 - 0) + "," + Chr(13) 'VlContNcRec
            Else
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
            End If
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                     'VlContNcRec
        End If
        If Presumido = False Then
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                     'VlTotContCumPer
        Else
            SQL = SQL + MSqlNum(TblConsM600("Cofins")) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlRetCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlOutDedCum
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlContCumRec
        SQL = SQL + MSqlNum(0) + ")"                                                   'VlTotContRec
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlRDedCofins) AS Total" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND IndNatDed = '0'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF700 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    If TotalF700 <> 0 Then
        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
        SQL = SQL + " VlOutDedNc =  " + MSqlNum(TotalF700) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT SUM(VlRDedCofins) AS Total" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND IndNatDed = '1'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalF700 = MVal(TblCons("Total"))
    Set TblCons = Nothing
    If TotalF700 <> 0 Then
        SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
        SQL = SQL + " VlOutDedCum =  " + MSqlNum(TotalF700) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlContNcRec = VlTotContNcDev - VlRetNc - VlOutDedNc "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlContCumRec = VlTotContCumPer - VlRetCum - VlOutDedCum "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET" + Chr(13)
    SQL = SQL + " VlTotContRec = VlContNcRec + VlContCumRec "
    AbreTabela.SqlSELECT (SQL)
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
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                  'Registro
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM610("CodCont")) + "," + Chr(13)                    'CodCont
    SQL = SQL + MSqlNum(TblConsM610("Total")) + "," + Chr(13)                      'VlRecBrt
    SQL = SQL + MSqlNum(TblConsM610("BaseCofins")) + "," + Chr(13)                 'VlBcCont
    SQL = SQL + MSqlNum(TblConsM610("AliqCofins")) + "," + Chr(13)                 'AliqCofins
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'QuantBcCofins
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'AliqCofinsQuant
    SQL = SQL + MSqlNum(TblConsM610("Cofins")) + "," + Chr(13)                     'VlContApur
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusAcres
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                         'VlAjusReduc
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'VlContDifer
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'VlContDiferAnt
    SQL = SQL + MSqlNum(TblConsM610("Cofins")) + ")"                               'VlContPer
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
Private Sub Registro_M800()
    '****************************************************************************************************************************
    '********************************************* REGISTRO M800 ****************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO M800 "
    LblMns.Caption = "M800-Debito de Cofins": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM800" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM810" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT  MAX(Registro) + 1 AS Registro FROM LivSpedPisCofinsM800" + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Registro,1,2) = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = MVal(TblCons("Registro"))
    '****************************************************************************************************************************
    Registro = TblWorkEmp("Empresa") + Mid(PFormat(Registro, "##########"), 3)
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* REGISTRO M800 ****************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT A.CstCofins,B.Descricao,SUM(A.Total) AS Total" + Chr(13)
    SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A,LivStributariaPisCofins B" + Chr(13)
    SQL = SQL + " WHERE A.CstCofins BETWEEN '04' AND '09'" + Chr(13)
    SQL = SQL + " AND   A.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   A.CstCofins = B.Codigo" + Chr(13)
    SQL = SQL + EmpresaBase
    SQL = SQL + " GROUP BY A.CstCofins,B.Descricao" + Chr(13)
    SQL = SQL + " ORDER BY A.CstCofins,B.Descricao"
    Set TblConsM800 = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsM800.EOF) Then
        TblConsM800.MoveFirst
        While Not (TblConsM800.EOF)
            GoSub M800
            '****************************************************************************************************************************
            '********************************************* REGISTRO M810 ****************************************************************
            '****************************************************************************************************************************
            SQL = " SELECT A.NatRec,A.CstCofins,B.Descricao,SUM(A.Total) AS Total" + Chr(13)
            SQL = SQL + " FROM " + TabLivSpedPisCofinsApur + " A,LivStributariaPisCofins B" + Chr(13)
            SQL = SQL + " WHERE A.CstCofins BETWEEN '04' AND '49'" + Chr(13)
            SQL = SQL + " AND   A.Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
            SQL = SQL + " AND   A.CstCofins = B.Codigo" + Chr(13)
            SQL = SQL + " AND   A.CstCofins = " + MSqlStr(TblConsM800("CstCofins")) + Chr(13)
            SQL = SQL + EmpresaBase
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
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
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
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                     'Empresa
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                        'Data
    SQL = SQL + MSqlStr(TblConsM810("NatRec")) + "," + Chr(13)                     'NatRec
    SQL = SQL + MSqlNum(TblConsM810("Total")) + "," + Chr(13)                      'VlRec
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                        'CodCta
    SQL = SQL + MSqlStr(TblConsM810("Descricao")) + ")" + Chr(13)                  'DescCompl
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
Private Sub Calcular0111()
    '****************************************************************************************************************************
    '********************************************* REGISTRO 0111 ****************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivSpedPisCofins0111" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR(Data,'MMYY') = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + EmpresaBase
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT SUM(NVL(BasePis,0)) AS Total FROM VendaPedido" + Chr(13)
    SQL = SQL + " WHERE DataPedido BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   Nota IS NOT NULL"
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumTribMi = MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(NVL(BasePis,0)) AS Total FROM VendaEcf" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    'SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumTribMi = RecBruNcumTribMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ValorContabil - NVL(BasePis,0)) AS Total FROM VendaPedido" + Chr(13)
    SQL = SQL + " WHERE DataPedido BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   Nota IS NOT NULL"
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumNtMi = MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(ValorContabil - NVL(BasePis,0))  AS Total FROM VendaEcf" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    'SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumNtMi = RecBruNcumNtMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(VlrOper) AS Total FROM LivsPedPisCofinsF100" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND IndOper = '1'"
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumTribMi = RecBruNcumTribMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT SUM(VlrOper) AS Total FROM LivsPedPisCofinsF100" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataInicio) + " AND " + MsqlDat(DataTermino) + Chr(13)
    SQL = SQL + EmpresaBase + Chr(13)
    SQL = SQL + " AND IndOper = '2'"
    Set TblCons0111 = AbreTabela.SqlSELECT(SQL)
    RecBruNcumNtMi = RecBruNcumNtMi + MVal(TblCons0111("Total"))
    Set TblCons0111 = Nothing
    '****************************************************************************************************************************
    RecBruNcumExp = 0
    RecBruCum = 0
    RecBruToTal = RecBruNcumTribMi + RecBruNcumNtMi
    '****************************************************************************************************************************
    SQL = "SELECT MAX(Registro) FROM LivSpedPisCofins0111 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
    Registro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
    Set TblConsReg = Nothing
    Registro = TblWorkEmp("Empresa") + Mid(Registro, 3)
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
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + MsqlDat(DataInicio) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruNcumTribMi) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruNcumNtMi) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruNcumExp) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruCum) + "," + Chr(13)
    SQL = SQL + MSqlNum(RecBruToTal) + ")"
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Form_Unload(Cancel As Integer)
'    If Left(Transfer, 7) <> "APURADO" Then
'       FrmLivSpedPisCofins.Show
'    Else
'       Unload FrmLivSpedPisCofins
'       FrmLivSpedPisCofins1100.Show
'    End If
    
'   FrmLivSpedPisCofins.Show
End Sub



