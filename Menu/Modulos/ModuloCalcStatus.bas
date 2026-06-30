Attribute VB_Name = "ModuloCalcStatus"
Public Function CalcularStatus(ByVal Codigo As String, ByVal DataBase As Date) As String
    Dim SqlStatus As String
    If Codigo = "" Then Exit Function
    SqlStatus = " SELECT * FROM VendaStatus WHERE Codigo = " + MSqlStr(Codigo)
    Set TblConsFuncStatus = AbreTabela.SqlSELECT(SqlStatus)
    If TblConsFuncStatus.EOF Then
        VencimentoReal = Data
        Set TblConsFuncStatus = Nothing
        Exit Function
    End If
    '****************************************************************************************************************************
    Base = TblConsFuncStatus("Base")
    PrazoDias = TblConsFuncStatus("PrazoDias")
    FixoSemana = TblConsFuncStatus("FixoSemana")
    FixoMes = TblConsFuncStatus("FixoMes")
    Faixa = TblConsFuncStatus("Faixa")
    '****************************************************************************************************************************
    If Len(Trim(Faixa)) <> 0 Then
        PrazoDias = "0"
    End If
    VencimentoBase = Format(DataBase + Val(PrazoDias), "DD/MM/YYYY")
    VencimentoReal = Format(DataBase + Val(PrazoDias), "DD/MM/YYYY")
    If FixoMes = "X" Then
        DiaVen = Left(VencimentoReal, 2)
        MesVen = Mid(VencimentoReal, 4, 2)
        AnoVen = Right(VencimentoReal, 4)
        Barra = 0
100
        Barra = InStr(Barra + 1, Faixa, "/")
        If Barra = 0 Then GoTo 300
        DiaMin = Mid(Faixa, Barra - 2, 2)
        DiaMax = Mid(Faixa, Barra + 1, 2)
        MesPrx = Mid(Faixa, Barra + 3, 1)
        DttVen = Mid(Faixa, Barra + 4, 2)
        If DiaVen >= DiaMin And DiaVen <= DiaMax Then GoTo 200
        GoTo 100
200
        DiaVen = DttVen
        If MesPrx = "P" Then
            MesVen = MesVen + 1
            If MesVen = 13 Then
                MesVen = 1
                AnoVen = AnoVen + 1
            End If
        End If
        MascTip = "##": MascCpo = DiaVen: Mascara: DiaVen = MascRet
        MascTip = "##": MascCpo = MesVen: Mascara: MesVen = MascRet
        MascTip = "####": MascCpo = AnoVen: Mascara: AnoVen = MascRet
        '************************************************************************************************************************
        If MesVen = "04" Or MesVen = "06" Or MesVen = "09" Or MesVen = "11" Then
           If DiaVen > "30" Then DiaVen = "30"
        End If
        '************************************************************************************************************************
        VencimentoReal = DiaVen + "/" + MesVen + "/" + AnoVen
        If VencimentoReal <= VencimentoBase Then
            MesVen = MesVen + 1
            If MesVen = 13 Then
                MesVen = 1
                AnoVen = AnoVen + 1
            End If
            MascTip = "##": MascCpo = DiaVen: Mascara: DiaVen = MascRet
            MascTip = "##": MascCpo = MesVen: Mascara: MesVen = MascRet
            MascTip = "####": MascCpo = AnoVen: Mascara: AnoVen = MascRet
            VencimentoReal = DiaVen + "/" + MesVen + "/" + AnoVen
        End If
    End If
300
    If FixoSemana <> "" Then
        For A = 0 To 6
            Sem = UCase(Left(Format(CDate(VencimentoReal) + A, "Long Date"), 3))
            If Sem = "SUN" Or Sem = "DOM" Then DiaSem = "1"
            If Sem = "MON" Or Sem = "SEG" Then DiaSem = "2"
            If Sem = "TUE" Or Sem = "TER" Then DiaSem = "3"
            If Sem = "WED" Or Sem = "QUA" Then DiaSem = "4"
            If Sem = "THU" Or Sem = "QUI" Then DiaSem = "5"
            If Sem = "FRY" Or Sem = "SEX" Then DiaSem = "6"
            If Sem = "SAT" Or Sem = "SÁB" Then DiaSem = "7"
            If DiaSem = FixoSemana Then
                VencimentoReal = Format(CDate(VencimentoReal) + A, "DD/MM/YYYY")
                Exit For
            End If
        Next A
    End If
    If Mid(VencimentoReal, 4, 2) = "02" And Left(VencimentoReal, 2) > "28" Then
        VencimentoReal = "28/02/" + Right(VencimentoReal, 4)
    End If
    DataBase = CDate(VencimentoReal) - 1
    FeriadoOk = False
500
    DataBase = CDate(DataBase) + 1
    Sem = UCase(Left(Format(DataBase, "Long Date"), 3))
    If Not (Sem = "SÁB" Or Sem = "DOM" Or Sem = "SAT" Or Sem = "SUN") Then
        MascTip = "##/##/####": MascCpo = DataBase: Mascara
        SQL = " SELECT * FROM CadFeriado WHERE Data = " + MascRetSql
        AbreTabela.SqlSELECT (SQL)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            VencimentoReal = Format(CDate(DataBase), "DD/MM/YYYY")
            If FeriadoOk = False Then
                CalcularStatus = VencimentoReal
                Exit Function
            Else
                GoTo 300
            End If
        Else
            FeriadoOk = True
        End If
    End If
    GoTo 500
End Function
Public Function CalcularJurDesc(ByVal Valor As Double, ByVal DataVencto As Date, ByVal DataBase As Date, Optional ByVal TipoDoc As String = "  ") As Double
    Dim SqlTmp As String
    SqlTmp = "SELECT * FROM RecJurosMes"
    Set TblCalcularJurDesc = AbreTabela.SqlSELECT(SqlTmp)
    If TipoDoc <> "DV" Then
       Percentual = TblCalcularJurDesc("Juros")
    Else
       Percentual = TblCalcularJurDesc("JurosDv")
    End If
    Carencia = TblCalcularJurDesc("Carencia")
    Desconto = MNull(TblCalcularJurDesc("Desconto"))
    Set TblCalcularJurDesc = Nothing
    DifDias = DataBase - DataVencto
    If Abs(DifDias) <= Carencia Then
       CalcularJurDesc = Valor
    Else
       If Desconto = "" And DifDias < 0 Then
          CalcularJurDesc = Valor
       Else
          CalcularJurDesc = MFormat(Valor + (Valor * Percentual / 30 / 100 * DifDias), "999999999#,##")
       End If
    End If
End Function
Public Function CalcularJurosDV(ByVal Forms As Form, ByVal Registro As String)
    Dim Form_Ctrl As Control
    Dim FormVincCtrl As String
    Dim FormVincDados As String
    '**********************************************************************************
    Dim TotalJuros As Double
    Dim TotalRc As Double
    '**********************************************************************************
    TotalJuros = 0
    TotalRc = 0
    '**********************************************************************************
    Dim PerJurosDv As Double
    '**********************************************************************************
    SQL = " SELECT JurosDv FROM RecJurosMes "
    Set TblConsDoCJur = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDoCJur.EOF) Then
        PerJurosDv = MVal(TblConsDoCJur("JurosDv"))
    End If
    Set TblConsDoCJur = Nothing
    '**********************************************************************************
    SQL = " SELECT D.Registro AS Registro," + Chr(13)
    SQL = SQL + " NVL(D.Ficha,'000000') AS Ficha," + Chr(13)
    SQL = SQL + " D.Cartao AS Cartao," + Chr(13)
    SQL = SQL + " D.Cobrador||'-'||B.Nome AS Cobrador," + Chr(13)
    SQL = SQL + " A.Nome AS Nome," + Chr(13)
    SQL = SQL + " A.CgcCpf AS CgcCpf," + Chr(13)
    SQL = SQL + " D.Especie AS Especie," + Chr(13)
    SQL = SQL + " D.Documento AS Documento," + Chr(13)
    SQL = SQL + " D.Emissao AS Emissao," + Chr(13)
    SQL = SQL + " D.Vencimento AS Vencimento," + Chr(13)
    SQL = SQL + " D.Valor AS Valor" + Chr(13)
    SQL = SQL + " FROM CobDoc D,CobDocCobr C,CadCliente A,CobCobrador B" + Chr(13)
    SQL = SQL + " WHERE C.Registro = D.Registro" + Chr(13)
    SQL = SQL + " AND   D.Cartao = A.Cartao" + Chr(13)
    SQL = SQL + " AND   D.Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND   D.Especie = " + MSqlStr("DV") + Chr(13)
    SQL = SQL + " AND   D.Pagamento IS NULL"
    Set TblConsDoCJur = AbreTabela.SqlSELECT(SQL)
    FormVincCtrl = "TxtRegistro": FormVincDados = TblConsDoCJur("Registro"): GoSub Controle
    FormVincCtrl = "TxtFicha": FormVincDados = TblConsDoCJur("Ficha"): GoSub Controle
    FormVincCtrl = "LblDataBase": FormVincDados = "DATA BASE : " + MFormat(TblWorkEmp("Data"), "##/##/####"): GoSub Controle
    FormVincCtrl = "LblNome": FormVincDados = TblConsDoCJur("Nome"): GoSub Controle
    FormVincCtrl = "LblCnpj": FormVincDados = TblConsDoCJur("CgcCpf"): GoSub Controle
    FormVincCtrl = "LblCobrador": FormVincDados = TblConsDoCJur("Cobrador"): GoSub Controle
    FormVincCtrl = "LblEspecie": FormVincDados = TblConsDoCJur("Especie"): GoSub Controle
    FormVincCtrl = "LblDocumento": FormVincDados = TblConsDoCJur("Documento"): GoSub Controle
    FormVincCtrl = "LblEmissao": FormVincDados = MFormat(TblConsDoCJur("Emissao"), "##/##/####"): GoSub Controle
    FormVincCtrl = "LblVencimento": FormVincDados = MFormat(TblConsDoCJur("Vencimento"), "##/##/####"): GoSub Controle
    FormVincCtrl = "LblValor": FormVincDados = MFormat(TblConsDoCJur("Valor"), "99999999#,##"): GoSub Controle
    FormVincCtrl = "LblValorPrincipal": FormVincDados = MFormat(TblConsDoCJur("Valor"), "99999999#,##"): GoSub Controle
    '**********************************************************************************
    Arq = "C:\Linner\Video"
    Open Arq For Output Access Write Shared As #1
    '**********************************************************************************
    Print #1, String(80, "*")
    Ms = "CALCULO DE JUROS DE DOCUMENTOS 'DV'                " + MFormat(Date, "##/##/####") + "  " + CStr(Time)
    Print #1, "* " + MCenterSt(Ms, 76) + " *"
    Print #1, String(80, "*")
    Print #1, "*" + Space(78) + "*"
    Ms = "REGISTRO : " + TblConsDoCJur("Registro") + "     FICHA : " + TblConsDoCJur("Ficha") + "  " + MFormat(TblWorkEmp("Data"), "##/##/####")
    Print #1, "* " + MCenterSt(Ms, 76) + " *"
    Print #1, "*" + Space(78) + "*"
    Print #1, "* " + MCenterSt(TblConsDoCJur("Nome"), 76) + " *"
    Print #1, "* " + MCenterSt(TblConsDoCJur("CgcCpf"), 76) + " *"
    Print #1, "* " + MCenterSt(TblConsDoCJur("Cobrador"), 76) + " *"
    Print #1, "*" + Space(78) + "*"
    Ms = "DOCUMENTO : " + TblConsDoCJur("Especie") + "  " + TblConsDoCJur("Documento")
    Print #1, "* " + MCenterSt(Ms, 76) + " *"
    Print #1, "*" + Space(78) + "*"
    Print #1, "*                                                   EMISSÃO      :  " + MFormat(TblConsDoCJur("Emissao"), "##/##/####") + " *"
    Print #1, "*                                                   VENCIMENTO   :  " + MFormat(TblConsDoCJur("Vencimento"), "##/##/####") + " *"
    Print #1, "*" + Space(78) + "*"
    Print #1, "*                                                   VALOR        :" + MFormat(TblConsDoCJur("Valor"), "99999999#,##") + " *"
    '**********************************************************************************
    SaldoBase = TblConsDoCJur("Valor")
    DataBase = TblConsDoCJur("Vencimento")
    '**********************************************************************************
    SQL = " SELECT Emissao, ABS(Valor) AS Valor FROM  CobDoc " + Chr(13)
    SQL = SQL + " WHERE Ficha = " + MSqlStr(TblConsDoCJur("Ficha")) + Chr(13)
    SQL = SQL + " AND Especie = " + MSqlStr(UCase("RC")) + Chr(13)
    SQL = SQL + " ORDER BY Emissao"
    Set TblConsDocRc = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDocRc.EOF) Then
       TblConsDocRc.MoveFirst
       While Not (TblConsDocRc.EOF)
            '*****************************************************************************************
            Dias = CDate(TblConsDocRc("Emissao")) - CDate(DataBase)
            If Dias < 0 Then Dias = 0
            VlrJuros = Int(MVal(SaldoBase) * PerJurosDv / 30 * Dias) / 100
            TotalJuros = TotalJuros + VlrJuros
            TotalRc = TotalRc + TblConsDocRc("Valor")
            Print #1, "*" + Space(78) + "*"
            Print #1, "* " + MLeftSt(MFormat(TblConsDocRc("Emissao"), "##/##/####") + " " + CStr(Dias) + " DIAS DA DATA BASE : " + MFormat(DataBase, "##/##/####"), 50) + "JUROS        :" + MFormat(VlrJuros, "99999999#,##") + " *"
            '*****************************************************************************************
            SaldoBase = SaldoBase + VlrJuros
            '*****************************************************************************************
            Print #1, "*                                                   VALOR BASE   :" + MFormat(SaldoBase, "99999999#,##") + " *"
            Print #1, "*                                                   VALOR RC     :" + MFormat(TblConsDocRc("Valor"), "99999999#,##") + " *"
            '*****************************************************************************************
            SaldoBase = SaldoBase - TblConsDocRc("Valor")
            '*****************************************************************************************
            Print #1, "*                                                   SALDO        :" + MFormat(SaldoBase, "99999999#,##") + " *"
            '*****************************************************************************************
            DataBase = TblConsDocRc("Emissao")
            '*****************************************************************************************
            FormVincCtrl = "LblEmissaoRc": FormVincDados = MFormat(DataBase, "##/##/####"): GoSub Controle
            '*****************************************************************************************
            TblConsDocRc.MoveNext
       Wend
    End If
    '*****************************************************************************************
    FormVincCtrl = "LblValorRc": FormVincDados = MFormat(TotalRc, "99999999#,##"): GoSub Controle
    FormVincCtrl = "LblJurosAnterior": FormVincDados = MFormat(TotalJuros, "99999999#,##"): GoSub Controle
    FormVincCtrl = "LblValorBase": FormVincDados = MFormat(SaldoBase, "99999999#,##"): GoSub Controle
    '*****************************************************************************************
    Dias = CDate(TblWorkEmp("Data")) - CDate(DataBase)
    If Dias < 0 Then Dias = 0
    VlrJuros = Int(MVal(SaldoBase) * PerJurosDv / 30 * Dias) / 100
    TotalJuros = TotalJuros + VlrJuros
    Print #1, "*" + Space(78) + "*"
    Print #1, "* " + MLeftSt(MFormat(TblWorkEmp("Data"), "##/##/####") + " " + CStr(Dias) + " DIAS DA DATA BASE : " + MFormat(DataBase, "##/##/####"), 50) + "JUROS        :" + MFormat(VlrJuros, "99999999#,##") + " *"
    '*****************************************************************************************
    SaldoBase = SaldoBase + VlrJuros
    '*****************************************************************************************
    FormVincCtrl = "LblJurosFinal": FormVincDados = MFormat(VlrJuros, "99999999#,##"): GoSub Controle
    FormVincCtrl = "TxtJuros": FormVincDados = MFormat(VlrJuros, "99999999#,##"): GoSub Controle
    FormVincCtrl = "LblReceber": FormVincDados = MFormat(SaldoBase, "99999999#,##"): GoSub Controle
    FormVincCtrl = "LblJurosPer": FormVincDados = CStr(PerJurosDv) + "% Mes": GoSub Controle
    '*****************************************************************************************
    Print #1, "*                                                   VALOR BASE   :" + MFormat(SaldoBase, "99999999#,##") + " *"
    Print #1, "*                                                   VALOR RC     :" + MFormat(0, "99999999#,##") + " *"
    '*****************************************************************************************
    Print #1, "*                                                   SALDO        :" + MFormat(SaldoBase, "99999999#,##") + " *"
    '*****************************************************************************************
    Print #1, String(80, "*")
    '*****************************************************************************************
    Print #1, "*                                                   PRINCIPAL    :" + MFormat(TblConsDoCJur("Valor"), "99999999#,##") + " *"
    Print #1, "*                                                   RCs RECEBIDOs:" + MFormat(TotalRc, "99999999#,##") + " *"
    Print #1, "* " + MLeftSt("BASE DE " + CStr(PerJurosDv) + " % AO MÊS", 50) + "JUROS        :" + MFormat(TotalJuros, "99999999#,##") + " *"
    Print #1, "*                                                   SALDO FINAL  :" + MFormat(SaldoBase, "99999999#,##") + " *"
    '*****************************************************************************************
    Print #1, String(80, "*")
    '*****************************************************************************************
    Close #1
    Set TblConsDoCJur = Nothing
    Exit Function
Controle:
    For Each Form_Ctrl In Forms
        If UCase(Form_Ctrl.Name) = UCase(FormVincCtrl) Then
           Form_Ctrl = FormVincDados
           Exit For
        End If
    Next
    Return
End Function
