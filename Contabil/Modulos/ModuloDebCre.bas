Attribute VB_Name = "ModuloDebCre"
Public Function SaldoConta(Redutor As String, DC As String, MesAno As String)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim SaldoInicial As Double
    Dim Valor  As Double
    Dim ValorTotal As Double
    '****************************************************************************************************************************
    Dim MesAnoBase As String
   '****************************************************************************************************************************
    DataIni = MFormat("01" + MesAno, "##/##/####")
    MaxData = DataIni
    For A = 1 To 31
        If Format(CDate(DataIni) + A, "MMYY") <> Format(CDate(DataIni), "MMYY") Then Exit For
        MaxData = Format(CDate(DataIni) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    '****************************************************************************************************************************
    If DC = "D" Then
        SQL = "SELECT CCustoDebite AS CCusto,SUM(Valor) AS Valor FROM ContLancamento " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Debite =  " + AspTip + Redutor + AspTip + Chr(13)
        SQL = SQL + " GROUP BY CCustoDebite" + Chr(13)
    Else
        SQL = "SELECT CCustoCredite AS CCusto,SUM(Valor) AS Valor FROM ContLancamento " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Credite =  " + AspTip + Redutor + AspTip + Chr(13)
        SQL = SQL + " GROUP BY CCustoCredite" + Chr(13)
    End If
    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsSdo.EOF) Then
        TblConsSdo.MoveFirst
        While Not (TblConsSdo.EOF)
            Valor = TblConsSdo("Valor")
            ValorTotal = ValorTotal + TblConsSdo("Valor")
            CCusto = TblConsSdo("CCusto")
            '****************************************************************************************************************************
            SQL = "SELECT Classificacao,Elementar FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
            Set TblConsSdoTmp = AbreTabela.SqlSELECT(SQL)
            Classificacao = TblConsSdoTmp("Classificacao")
            Elementar = TblConsSdoTmp("Elementar")
            Set TblConsSdoTmp = Nothing
            '****************************************************************************************************************************
            MesAnoBase = MesAno
            '****************************************************************************************************************************
            While Not (Right(MesAnoBase, 2) + Left(MesAnoBase, 2) > Format(Date, "YYMM"))
                SQL = "SELECT SaldoInicial FROM ContPlanoSaldoCC " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
                SQL = SQL + " AND "
                SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
                SQL = SQL + " AND "
                SQL = SQL + " CCusto  =  " + AspTip + CCusto + AspTip
                Set TblConsSdoTmp = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsSdoTmp.EOF) Then
                    '****************************************************************************************************************************
                    SaldoInicial = TblConsSdoTmp("SaldoInicial")
                    '****************************************************************************************************************************
                    If DC = "D" Then
                        SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
                        SQL = SQL + " Debito = " + MSqlStr(MStr(Valor)) + "," + Chr(13)
                        SQL = SQL + " SaldoFinal = SaldoInicial - " + MSqlStr(MStr(Valor)) + " + Credito" + Chr(13)
                        SQL = SQL + " WHERE " + Chr(13)
                        SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                        SQL = SQL + " AND " + Chr(13)
                        SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
                        SQL = SQL + " AND "
                        SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
                        SQL = SQL + " AND "
                        SQL = SQL + " CCusto  =  " + AspTip + CCusto + AspTip
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
                        SQL = SQL + " Credito = " + MSqlStr(MStr(Valor)) + "," + Chr(13)
                        SQL = SQL + " SaldoFinal = SaldoInicial - Debito + " + MSqlStr(MStr(Valor)) + Chr(13)
                        SQL = SQL + " WHERE " + Chr(13)
                        SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                        SQL = SQL + " AND " + Chr(13)
                        SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
                        SQL = SQL + " AND "
                        SQL = SQL + " Redutor = " + AspTip + Redutor + AspTip
                        SQL = SQL + " AND "
                        SQL = SQL + " CCusto = " + AspTip + CCusto + AspTip
                        AbreTabela.SqlSELECT (SQL)
                    End If
                Else
                    SQL = "SELECT SaldoFinal FROM ContPlanoSaldoCC " + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND " + Chr(13)
                    SQL = SQL + " MesAno = " + AspTip + MDataAnt(MesAnoBase) + AspTip
                    SQL = SQL + " AND "
                    SQL = SQL + " Redutor = " + AspTip + Redutor + AspTip
                    SQL = SQL + " AND "
                    SQL = SQL + " CCusto = " + AspTip + CCusto + AspTip
                    Set TblConsSdoTmp = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsSdoTmp.EOF) Then
                       SaldoInicial = TblConsSdoTmp("SaldoFinal")
                    Else
                       SaldoInicial = 0
                    End If
                    Set TblConsSdoTmp = Nothing
                    '****************************************************************************************************************************
                    If DC = "D" Then
                        SQL = " INSERT INTO ContPlanoSaldoCC (" + Chr(13)
                        SQL = SQL + " Redutor," + Chr(13)
                        SQL = SQL + " Empresa," + Chr(13)
                        SQL = SQL + " CCusto," + Chr(13)
                        SQL = SQL + " MesAno," + Chr(13)
                        SQL = SQL + " SaldoInicial," + Chr(13)
                        SQL = SQL + " Debito," + Chr(13)
                        SQL = SQL + " Credito," + Chr(13)
                        SQL = SQL + " SaldoFinal," + Chr(13)
                        SQL = SQL + " Classificacao," + Chr(13)
                        SQL = SQL + " Elementar)" + Chr(13)
                        SQL = SQL + " VALUES (" + Chr(13)
                        SQL = SQL + MSqlStr(Redutor) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(CCusto) + "," + Chr(13)
                        SQL = SQL + MSqlStr(MesAnoBase) + "," + Chr(13)
                        SQL = SQL + MSqlStr(MStr(SaldoInicial)) + "," + Chr(13)
                        SQL = SQL + MSqlStr(MStr(Valor)) + "," + Chr(13)
                        SQL = SQL + MSqlStr("0") + "," + Chr(13)
                        SQL = SQL + MSqlStr(MStr(SaldoInicial - Valor)) + "," + Chr(13)
                        SQL = SQL + MSqlStr(Classificacao) + "," + Chr(13)
                        SQL = SQL + MSqlStr(Elementar) + ")" + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = " INSERT INTO ContPlanoSaldoCC (" + Chr(13)
                        SQL = SQL + " Redutor," + Chr(13)
                        SQL = SQL + " Empresa," + Chr(13)
                        SQL = SQL + " CCusto," + Chr(13)
                        SQL = SQL + " MesAno," + Chr(13)
                        SQL = SQL + " SaldoInicial," + Chr(13)
                        SQL = SQL + " Debito," + Chr(13)
                        SQL = SQL + " Credito," + Chr(13)
                        SQL = SQL + " SaldoFinal," + Chr(13)
                        SQL = SQL + " Classificacao," + Chr(13)
                        SQL = SQL + " Elementar)" + Chr(13)
                        SQL = SQL + " VALUES (" + Chr(13)
                        SQL = SQL + MSqlStr(Redutor) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(CCusto) + "," + Chr(13)
                        SQL = SQL + MSqlStr(MesAnoBase) + "," + Chr(13)
                        SQL = SQL + MSqlStr(MStr(SaldoInicial)) + "," + Chr(13)
                        SQL = SQL + MSqlStr(MStr("0")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(MStr(Valor)) + "," + Chr(13)
                        SQL = SQL + MSqlStr(MStr(SaldoInicial + Valor)) + "," + Chr(13)
                        SQL = SQL + MSqlStr(Classificacao) + "," + Chr(13)
                        SQL = SQL + MSqlStr(Elementar) + ")" + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    End If
                End If
                MesAnoBase = MDataPrx(MesAnoBase)
            Wend
            TblConsSdo.MoveNext
        Wend
    End If
    Set TblConsSdo = Nothing
    '****************************************************************************************************************************
    MesAnoBase = MesAno
    '****************************************************************************************************************************
     While Not (Right(MesAnoBase, 2) + Left(MesAnoBase, 2) > Format(Date, "YYMM"))
        SQL = "SELECT Redutor FROM ContPlanoSaldo " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
        Set TblConsSdoTmp = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSdoTmp.EOF) Then
            If DC = "D" Then
                SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
                SQL = SQL + " Debito = " + MSqlStr(MStr(ValorTotal)) + "," + Chr(13)
                SQL = SQL + " SaldoFinal = SaldoInicial - " + MSqlStr(MStr(ValorTotal)) + " + Credito" + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
                SQL = SQL + " AND "
                SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
                SQL = SQL + " Credito = " + MSqlStr(MStr(ValorTotal)) + "," + Chr(13)
                SQL = SQL + " SaldoFinal = SaldoInicial - Debito + " + MSqlStr(MStr(ValorTotal)) + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
                SQL = SQL + " AND "
                SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
                AbreTabela.SqlSELECT (SQL)
            End If
        Else
            SQL = "SELECT SaldoFinal FROM ContPlanoSaldo " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " MesAno = " + AspTip + MDataAnt(MesAnoBase) + AspTip
            SQL = SQL + " AND "
            SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
            Set TblConsSdoTmp = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsSdoTmp.EOF) Then
               SaldoInicial = TblConsSdoTmp("SaldoFinal")
            Else
               SaldoInicial = 0
            End If
            Set TblConsSdoTmp = Nothing
            '****************************************************************************************************************************
            If DC = "D" Then
                SQL = " INSERT INTO ContPlanoSaldo (" + Chr(13)
                SQL = SQL + " Redutor," + Chr(13)
                SQL = SQL + " Empresa," + Chr(13)
                SQL = SQL + " MesAno," + Chr(13)
                SQL = SQL + " SaldoInicial," + Chr(13)
                SQL = SQL + " Debito," + Chr(13)
                SQL = SQL + " Credito," + Chr(13)
                SQL = SQL + " SaldoFinal," + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Elementar)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(Redutor) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                SQL = SQL + MSqlStr(MesAnoBase) + "," + Chr(13)
                SQL = SQL + MSqlStr(MStr(SaldoInicial)) + "," + Chr(13)
                SQL = SQL + MSqlStr(MStr(ValorTotal)) + "," + Chr(13)
                SQL = SQL + MSqlStr(MStr("0")) + "," + Chr(13)
                SQL = SQL + MSqlStr(MStr(SaldoInicial - ValorTotal)) + "," + Chr(13)
                SQL = SQL + MSqlStr(Classificacao) + "," + Chr(13)
                SQL = SQL + MSqlStr(Elementar) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = " INSERT INTO ContPlanoSaldo (" + Chr(13)
                SQL = SQL + " Redutor," + Chr(13)
                SQL = SQL + " Empresa," + Chr(13)
                SQL = SQL + " MesAno," + Chr(13)
                SQL = SQL + " SaldoInicial," + Chr(13)
                SQL = SQL + " Debito," + Chr(13)
                SQL = SQL + " Credito," + Chr(13)
                SQL = SQL + " SaldoFinal," + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Elementar)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(Redutor) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                SQL = SQL + MSqlStr(MesAnoBase) + "," + Chr(13)
                SQL = SQL + MSqlStr(MStr(SaldoInicial)) + "," + Chr(13)
                SQL = SQL + MSqlStr(MStr("0")) + "," + Chr(13)
                SQL = SQL + MSqlStr(MStr(ValorTotal)) + "," + Chr(13)
                SQL = SQL + MSqlStr(MStr(SaldoInicial + ValorTotal)) + "," + Chr(13)
                SQL = SQL + MSqlStr(Classificacao) + "," + Chr(13)
                SQL = SQL + MSqlStr(Elementar) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
        MesAnoBase = MDataPrx(MesAnoBase)
    Wend
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Function
Public Function SaldoContaDC(Redutor As String, MesAno As String)
    If Redutor = "00000-0" Then Exit Function
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim SaldoInicial As Double
    Dim Debito  As Double
    Dim Credito As Double
    Dim TotalDebito As Double
    Dim TotalCredito As Double
    '****************************************************************************************************************************
    Dim MesAnoBase As String
   '****************************************************************************************************************************
    DataIni = MFormat("01" + MesAno, "##/##/####")
    MaxData = DataIni
    For A = 1 To 31
        If Format(CDate(DataIni) + A, "MMYY") <> Format(CDate(DataIni), "MMYY") Then Exit For
        MaxData = Format(CDate(DataIni) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    '****************************************************************************************************************************
    SQL = "SELECT CCusto,SUM(DECODE(DC," + AspTip + "D" + AspTip + ",Valor,0)) AS ValorDebito,SUM(DECODE(DC," + AspTip + "C" + AspTip + ",Valor,0)) AS ValorCredito" + Chr(13)
    SQL = SQL + " FROM(" + Chr(13)
    SQL = SQL + "      SELECT CCustoDebite AS CCusto," + AspTip + "D" + AspTip + " AS DC,SUM(Valor) AS Valor FROM ContLancamento " + Chr(13)
    SQL = SQL + "      WHERE " + Chr(13)
    SQL = SQL + "      Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "      AND " + Chr(13)
    SQL = SQL + "      Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "      AND " + Chr(13)
    SQL = SQL + "      Debite =  " + AspTip + Redutor + AspTip + Chr(13)
    SQL = SQL + "      GROUP BY CCustoDebite" + Chr(13)
    SQL = SQL + "      UNION" + Chr(13)
    SQL = SQL + "      SELECT CCustoCredite AS CCusto," + AspTip + "C" + AspTip + " AS DC,SUM(Valor) AS Valor FROM ContLancamento " + Chr(13)
    SQL = SQL + "      WHERE " + Chr(13)
    SQL = SQL + "      Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "      AND " + Chr(13)
    SQL = SQL + "      Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFin) + Chr(13)
    SQL = SQL + "      AND " + Chr(13)
    SQL = SQL + "      Credite =  " + AspTip + Redutor + AspTip + Chr(13)
    SQL = SQL + "      GROUP BY CCustoCredite" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " GROUP BY CCusto"
    Set TblConsSdoCC = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsSdoCC.EOF) Then
        TblConsSdoCC.MoveFirst
        TotalDebito = 0
        TotalCredito = 0
        While Not (TblConsSdoCC.EOF)
            '****************************************************************************************************************************
            Debito = TblConsSdoCC("ValorDebito")
            Credito = TblConsSdoCC("ValorCredito")
            TotalDebito = TotalDebito + TblConsSdoCC("ValorDebito")
            TotalCredito = TotalCredito + TblConsSdoCC("ValorCredito")
            CCusto = TblConsSdoCC("CCusto")
            '****************************************************************************************************************************
            SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
            SQL = SQL + " Debito = " + MSqlStr(MStr(Debito)) + "," + Chr(13)
            SQL = SQL + " Credito = " + MSqlStr(MStr(Credito)) + " " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " MesAno = " + MSqlStr(MesAno)
            SQL = SQL + " AND "
            SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
            SQL = SQL + " AND "
            SQL = SQL + " CCusto  =  " + AspTip + CCusto + AspTip
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            GoSub AjusteSaldoCC
            '****************************************************************************************************************************
            TblConsSdoCC.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
    SQL = SQL + " Debito = " + MSqlStr(MStr(TotalDebito)) + "," + Chr(13)
    SQL = SQL + " Credito = " + MSqlStr(MStr(TotalCredito)) + " " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " MesAno = " + MSqlStr(MesAno)
    SQL = SQL + " AND "
    SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    GoSub AjusteSaldo
    '****************************************************************************************************************************
    Set TblConsSdoCC = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Exit Function
'****************************************************************************************************************************
'****************************************************************************************************************************
AjusteSaldoCC:
    '****************************************************************************************************************************
    MesAnoBase = MesAno
    '****************************************************************************************************************************
    SQL = "SELECT Redutor,Empresa,SaldoInicial,Classificacao,Elementar FROM ContPlanoSaldoCC " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
    SQL = SQL + " AND "
    SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
    SQL = SQL + " AND "
    SQL = SQL + " CCusto  =  " + AspTip + CCusto + AspTip
    Set TblConsSdoBase = AbreTabela.SqlSELECT(SQL)
    Saldo = TblConsSdoBase("SaldoInicial")
    '****************************************************************************************************************************
     While Not (Right(MesAnoBase, 2) + Left(MesAnoBase, 2) > Format(Date, "YYMM"))
        SQL = "SELECT SaldoInicial,Debito,Credito FROM ContPlanoSaldoCC " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " CCusto  =  " + AspTip + CCusto + AspTip
        Set TblConsSdoTmp = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSdoTmp.EOF) Then
            SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
            SQL = SQL + " SaldoInicial = " + MSqlStr(MStr(Saldo)) + "," + Chr(13)
            '****************************************************************************************************************************
            Saldo = Saldo - TblConsSdoTmp("Debito") + TblConsSdoTmp("Credito")
            '****************************************************************************************************************************
            SQL = SQL + " SaldoFinal = " + MSqlStr(MStr(Saldo)) + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
            SQL = SQL + " AND "
            SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
            SQL = SQL + " AND "
            SQL = SQL + " CCusto  =  " + AspTip + CCusto + AspTip
            AbreTabela.SqlSELECT (SQL)
         Else
            SQL = " INSERT INTO ContPlanoSaldoCC (" + Chr(13)
            SQL = SQL + " Redutor," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " MesAno," + Chr(13)
            SQL = SQL + " CCusto," + Chr(13)
            SQL = SQL + " SaldoInicial," + Chr(13)
            SQL = SQL + " Debito," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " SaldoFinal," + Chr(13)
            SQL = SQL + " Classificacao," + Chr(13)
            SQL = SQL + " Elementar)" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TblConsSdoBase("Redutor")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblConsSdoBase("Empresa")) + "," + Chr(13)
            SQL = SQL + MSqlStr(MesAnoBase) + "," + Chr(13)
            SQL = SQL + AspTip + CCusto + AspTip + "," + Chr(13)
            SQL = SQL + MSqlStr(MStr(Saldo)) + "," + Chr(13)
            SQL = SQL + MSqlStr(MStr(0)) + "," + Chr(13)
            SQL = SQL + MSqlStr(MStr(0)) + "," + Chr(13)
            SQL = SQL + MSqlStr(MStr(Saldo)) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblConsSdoBase("Classificacao")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblConsSdoBase("Elementar")) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
         End If
         Set TblConsSdoTmp = Nothing
        '****************************************************************************************************************************
         MesAnoBase = MDataPrx(MesAnoBase)
        '****************************************************************************************************************************
     Wend
     '****************************************************************************************************************************
     Set TblConsSdoBase = Nothing
Return
'****************************************************************************************************************************
'****************************************************************************************************************************
'****************************************************************************************************************************
AjusteSaldo:
    '****************************************************************************************************************************
    MesAnoBase = MesAno
    '****************************************************************************************************************************
    SQL = "SELECT Redutor,Empresa,SaldoInicial,Classificacao,Elementar FROM ContPlanoSaldo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
    SQL = SQL + " AND "
    SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
    Set TblConsSdoBase = AbreTabela.SqlSELECT(SQL)
    Saldo = TblConsSdoBase("SaldoInicial")
    '****************************************************************************************************************************
     While Not (Right(MesAnoBase, 2) + Left(MesAnoBase, 2) > Format(Date, "YYMM"))
        SQL = "SELECT SaldoInicial,Debito,Credito FROM ContPlanoSaldo " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
        Set TblConsSdoTmp = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSdoTmp.EOF) Then
            SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
            SQL = SQL + " SaldoInicial = " + MSqlStr(MStr(Saldo)) + "," + Chr(13)
            '****************************************************************************************************************************
            Saldo = Saldo - TblConsSdoTmp("Debito") + TblConsSdoTmp("Credito")
            '****************************************************************************************************************************
            SQL = SQL + " SaldoFinal = " + MSqlStr(MStr(Saldo)) + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " MesAno = " + AspTip + MesAnoBase + AspTip
            SQL = SQL + " AND "
            SQL = SQL + " Redutor  =  " + AspTip + Redutor + AspTip
            AbreTabela.SqlSELECT (SQL)
         Else
            SQL = " INSERT INTO ContPlanoSaldo (" + Chr(13)
            SQL = SQL + " Redutor," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " MesAno," + Chr(13)
            SQL = SQL + " SaldoInicial," + Chr(13)
            SQL = SQL + " Debito," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " SaldoFinal," + Chr(13)
            SQL = SQL + " Classificacao," + Chr(13)
            SQL = SQL + " Elementar)" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(TblConsSdoBase("Redutor")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblConsSdoBase("Empresa")) + "," + Chr(13)
            SQL = SQL + MSqlStr(MesAnoBase) + "," + Chr(13)
            SQL = SQL + MSqlStr(MStr(Saldo)) + "," + Chr(13)
            SQL = SQL + MSqlStr(MStr(0)) + "," + Chr(13)
            SQL = SQL + MSqlStr(MStr(0)) + "," + Chr(13)
            SQL = SQL + MSqlStr(MStr(Saldo)) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblConsSdoBase("Classificacao")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblConsSdoBase("Elementar")) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
         End If
         Set TblConsSdoTmp = Nothing
        '****************************************************************************************************************************
         MesAnoBase = MDataPrx(MesAnoBase)
        '****************************************************************************************************************************
     Wend
     '****************************************************************************************************************************
     Set TblConsSdoBase = Nothing
Return
'****************************************************************************************************************************
'****************************************************************************************************************************
'****************************************************************************************************************************
End Function




