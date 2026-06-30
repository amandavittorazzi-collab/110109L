Attribute VB_Name = "ModuloEstoque"
Global EstoqueDatFim As String
Global EstoqueDatIni As String
Global EstoqueData As String
Global EstoqueDataFim As String
Global EstoqueDataIni As String
Global EstoqueEmpresa As String
Global EstoqueFimQtd As Double
Global EstoqueFimUni As Double
Global EstoqueFimVlr As Double
Global EstoqueIniQtd As Double
Global EstoqueIniUni As Double
Global EstoqueIniVlr As Double
Global EstoqueProduto As String
Public Function MEstoqueOnLine(ByVal CodigoProduto As String, Optional ByVal RegistroAtual As String = "", Optional ByVal BloqueioGems As Boolean = False, Optional ByVal BloqueioPedido As Boolean = False, Optional ByVal BloqueioConsulta As Boolean = False, Optional ByVal Empresa As String = "") As String
            If Empresa = "" Then Empresa = MSqlStr(TblWorkEmp("Empresa"))
            '****************************************************************************************************************************
            SaldoEstoque = 0
            For MEstLoop = 2 To Len(Empresa) Step 5
                Call VerEstoque("EstMovimento", Mid(Empresa, MEstLoop, 2), CodigoProduto, Format(Date, "DD/MM/YYYY"), "Final")
                SaldoEstoque = SaldoEstoque + EstoqueFimQtd
            Next MEstLoop
            '****************************************************************************************************************************
            '              BLOQUEIO
            '****************************************************************************************************************************
            SaldoGems = 0
            '****************************************************************************************************************************
            If BloqueioGems = True Then
                SQL = " SELECT G.TipoGems AS TipoGems,Sum(I.Quantidade * I.Embalagem) AS Quantidade " + Chr(13)
                SQL = SQL + " FROM  EstGemsItem I ,EstGems G" + Chr(13)
                SQL = SQL + " WHERE I.Registro = G.Registro" + Chr(13)
                SQL = SQL + " AND   I.Registro IN (" + Chr(13)
                SQL = SQL + "                      SELECT Registro FROM EstGems" + Chr(13)
                SQL = SQL + "                      WHERE Empresa IN(" + Empresa + ")" + Chr(13)
                SQL = SQL + "                      AND   Data BETWEEN " + MSqlDat(Format(Date - 90, "DD/MM/YYYY")) + " AND   SYSDATE" + Chr(13)
                SQL = SQL + "                      AND   TipoGems <> " + MSqlStr("8") + Chr(13)
                SQL = SQL + "                      AND   EstGems.UsuarioCadastro IS NOT NULL" + Chr(13)
                SQL = SQL + "                      AND   EstoqueOk IS NULL " + Chr(13)
                SQL = SQL + "                      AND (" + Chr(13)
                SQL = SQL + "                               (TipoGems='1' AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueEntrada IS NOT NULL))" + Chr(13)
                SQL = SQL + "                               OR" + Chr(13)
                SQL = SQL + "                               (TipoGems='2' AND   SUBSTR(Registro,3,6)<>Documento AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueEntrada IS NOT NULL OR EstoqueSaida IS NOT NULL))" + Chr(13)
                SQL = SQL + "                               OR" + Chr(13)
                SQL = SQL + "                               (TipoGems='3' AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueEntradaDV IS NOT NULL))" + Chr(13)
                SQL = SQL + "                               OR" + Chr(13)
                SQL = SQL + "                               (TipoGems='4' AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaidaDV IS NOT NULL))" + Chr(13)
                SQL = SQL + "                               OR" + Chr(13)
                SQL = SQL + "                               (TipoGems='5' AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida IS NOT NULL))" + Chr(13)
                SQL = SQL + "                               OR" + Chr(13)
                SQL = SQL + "                               (TipoGems='6' AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida IS NOT NULL))" + Chr(13)
                SQL = SQL + "                               OR" + Chr(13)
                SQL = SQL + "                               (TipoGems='7' AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueEntrada IS NOT NULL OR EstoqueSaida IS NOT NULL OR EstoqueEntradaDV IS NOT NULL OR EstoqueSaidaDV IS NOT NULL))" + Chr(13)
                SQL = SQL + "                           )" + Chr(13)
                SQL = SQL + "                      AND   ConferidoOk = " + MSqlStr("X") + Chr(13)
                SQL = SQL + "                      AND   Registro IN (SELECT Registro FROM EstGemsItem WHERE Produto = " + MSqlStr(CodigoProduto) + ")" + Chr(13)
                If Left(RegistroAtual, 1) = "G" Then
                    SQL = SQL + "                      AND   Registro <> " + MSqlStr(Mid(RegistroAtual, 2)) + Chr(13)
                End If
                SQL = SQL + "                     )" + Chr(13)
                SQL = SQL + " AND   I.Produto = " + MSqlStr(CodigoProduto) + Chr(13)
                SQL = SQL + " GROUP BY  G.TipoGems"
                Set TblConsBlq = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsBlq.EOF) Then
                   TblConsBlq.MoveFirst
                   While Not (TblConsBlq.EOF)
                       If TblConsBlq("TipoGems") = "1" Then SaldoGems = SaldoGems + TblConsBlq("Quantidade")
                       If TblConsBlq("TipoGems") = "2" Then SaldoGems = SaldoGems + TblConsBlq("Quantidade")
                       If TblConsBlq("TipoGems") = "3" Then SaldoGems = SaldoGems + TblConsBlq("Quantidade")
                       If TblConsBlq("TipoGems") = "4" Then SaldoGems = SaldoGems - TblConsBlq("Quantidade")
                      'If TblConsBlq("TipoGems") = "5" Then SaldoGems = SaldoGems + TblConsBlq("Quantidade")
                       If TblConsBlq("TipoGems") = "6" Then SaldoGems = SaldoGems - TblConsBlq("Quantidade")
                       If TblConsBlq("TipoGems") = "7" Then SaldoGems = SaldoGems - TblConsBlq("Quantidade")
                       TblConsBlq.MoveNext
                   Wend
                End If
                Set TblConsBlq = Nothing
            End If
            '****************************************************************************************************************************
            SaldoPedido = 0
            '****************************************************************************************************************************
            If BloqueioPedido = True Then
                SQL = " SELECT CASE WHEN P.Unidade <> I.Unidade THEN" + Chr(13)
                SQL = SQL + "     SUM(I.Quantidade * P.CompraFator / P.ConversorFator)" + Chr(13)
                SQL = SQL + " ELSE" + Chr(13)
                SQL = SQL + "     SUM(I.Quantidade)" + Chr(13)
                SQL = SQL + " END AS Quantidade  " + Chr(13)
                SQL = SQL + " FROM  VendaPedidoItem I ,CadProduto P" + Chr(13)
                SQL = SQL + " WHERE P.Codigo = I.Produto" + Chr(13)
                SQL = SQL + " AND   I.Registro IN (" + Chr(13)
                SQL = SQL + "                      SELECT Registro FROM VendaPedido" + Chr(13)
                SQL = SQL + "                      WHERE Empresa IN(" + Empresa + ")" + Chr(13)
                SQL = SQL + "                      AND   DataPedido BETWEEN " + MSqlDat(Format(Date - 90, "DD/MM/YYYY")) + " AND   SYSDATE" + Chr(13)
                SQL = SQL + "                      AND   EntSai = " + MSqlStr("S") + Chr(13)
               'SQL = SQL + "                      AND   Cfop IN ('5101','5102,'5103','5104','5107','5108','5111','5116','5118','5120','5405','5655','5656','6101','6102','6103','6107','6120','6405','6655')" + Chr(13)
                SQL = SQL + "                      AND   GemsOk IS NULL " + Chr(13)
                SQL = SQL + "                      AND   ConferidoOk IS NOT NULL " + Chr(13)
                SQL = SQL + "                      AND   CanceladoOk IS NULL " + Chr(13)
                SQL = SQL + "                      AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
                SQL = SQL + "                      AND   Registro IN (SELECT Registro FROM VendaPedidoItem WHERE Produto = " + MSqlStr(CodigoProduto) + ")" + Chr(13)
                If Left(RegistroAtual, 1) = "P" Then
                  SQL = SQL + "                      AND   Registro <> " + MSqlStr(Mid(RegistroAtual, 2)) + Chr(13)
                End If
                SQL = SQL + "                      AND   DataPedido BETWEEN " + MSqlDat(Format(Date - 90, "DD/MM/YYYY")) + " AND   SYSDATE" + Chr(13)
                SQL = SQL + "                     )" + Chr(13)
                SQL = SQL + " AND   I.Produto = " + MSqlStr(CodigoProduto) + Chr(13)
                SQL = SQL + " GROUP BY P.Unidade , I.Unidade"
                Set TblConsBlq = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsBlq.EOF) Then
                    SaldoPedido = TblConsBlq("Quantidade")
                End If
                Set TblConsBlq = Nothing
            End If
            '****************************************************************************************************************************
            SaldoConsulta = 0
            '****************************************************************************************************************************
            If BloqueioConsulta = True Then
                SQL = " SELECT SUM(Quantidade) AS Bloqueio " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + " VarCadConsulta " + Chr(13)
                SQL = SQL + " WHERE Produto = " + MSqlStr(CodigoProduto) + Chr(13)
                SQL = SQL + " AND   Empresa IN(" + Empresa + ")" + Chr(13)
                SQL = SQL + " AND   TipoConsulta IN(" + MSqlStr("2") + "," + MSqlStr("3") + "," + MSqlStr("4") + "," + MSqlStr("6") + ")" + Chr(13)
                SQL = SQL + " AND   GemsOk IS NULL"
                Set TblConsBlq = AbreTabela.SqlSELECT(SQL)
                SaldoConsulta = MVal(TblConsBlq("Bloqueio"))
                Set TblConsBlq = Nothing
            End If
            '****************************************************************************************************************************
            EstoqueOnLine = SaldoEstoque + SaldoGems - SaldoPedido - SaldoConsulta
            '****************************************************************************************************************************
            Ms = "ESTOQUE:" + CStr(Round(SaldoEstoque * 1000) / 1000)
            If BloqueioGems = True Then Ms = Ms + " + GEMS:" + CStr(Round(SaldoGems * 1000) / 1000)
            If BloqueioPedido = True Then Ms = Ms + " - VENDAS:" + CStr(Round(SaldoPedido * 1000) / 1000)
            If BloqueioConsulta = True Then Ms = Ms + " - Outras:" + CStr(Round(SaldoConsulta * 1000) / 1000)
            If BloqueioGems = True Or BloqueioPedido = True Or BloqueioConsulta = True Then Ms = Ms + " = SALDO:" + CStr(Round(EstoqueOnLine * 1000) / 1000)
            '****************************************************************************************************************************
            MEstoqueOnLine = Ms
            '****************************************************************************************************************************
End Function
Public Function MFormatUn(ByVal Qtd As String, ByVal Unidade As String, ByVal TamMasc As Integer) As String
    SqlTmp = " SELECT Decimais FROM CadProdutoUnidade WHERE Codigo = " + MSqlStr(Unidade)
    Set TblMFormatUn = AbreTabela.SqlSELECT(SqlTmp)
    If Not (TblMFormatUn.EOF) Then
        Decimais = TblMFormatUn("Decimais")
    Else
        Decimais = 0
    End If
    Set TblMFormatUn = Nothing
    MFormatUn = MFormat(MVal(Qtd), MascDecimaisFormat(String(TamMasc, "9"), Decimais))
End Function
Function VerEstoque(ByVal TblEstMovimento As String, ByVal Empresa As String, ByVal Produto As String, ByVal Data As String, ByVal Inicial_Final As String)
        If Left(UCase(Inicial_Final), 1) = "I" Then
            SqlTmp = " SELECT " + Chr(13)
            SqlTmp = SqlTmp + " Data, Inicial, InicialCM, InicialTotal,"
            SqlTmp = SqlTmp + " Final, FinalCM, FinalTotal"
            '************************************************************************************************************************
            SqlTmp = SqlTmp + " FROM (" + Chr(13)
            '************************************************************************************************************************
            SqlTmp = SqlTmp + "       SELECT *" + Chr(13)
            SqlTmp = SqlTmp + "       FROM (" + Chr(13)
            SqlTmp = SqlTmp + "             SELECT " + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Data AS Data," + Chr(13)
            SqlTmp = SqlTmp + "             EstMovimentoTipo.Codigo AS Codigo," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Registro AS Registro," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Gems AS Gems," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Inicial AS Inicial," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".InicialCM AS InicialCM," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".InicialTotal AS InicialTotal," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Final AS Final," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".FinalCM AS FinalCM," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".FinalTotal AS FinalTotal" + Chr(13)
            SqlTmp = SqlTmp + "             FROM  " + TblEstMovimento + ",EstMovimentoTipo " + Chr(13)
            SqlTmp = SqlTmp + "             WHERE " + TblEstMovimento + ".Tipo = EstMovimentoTipo.Tipo " + Chr(13)
            SqlTmp = SqlTmp + "             AND   " + TblEstMovimento + ".Produto = " + MSqlStr(Produto) + Chr(13)
            SqlTmp = SqlTmp + "             AND   " + TblEstMovimento + ".Empresa = " + MSqlStr(Empresa) + Chr(13)
            SqlTmp = SqlTmp + "             AND   " + TblEstMovimento + ".Data IN(" + Chr(13)
            SqlTmp = SqlTmp + "                                 SELECT MAX(Data)" + Chr(13)
            SqlTmp = SqlTmp + "                                 FROM " + Chr(13)
            SqlTmp = SqlTmp + "                                 " + TblEstMovimento + " " + Chr(13)
            SqlTmp = SqlTmp + "                                 WHERE " + Chr(13)
            SqlTmp = SqlTmp + "                                 Data <" + MSqlDat(Data) + Chr(13)
            SqlTmp = SqlTmp + "                                 AND " + Chr(13)
            SqlTmp = SqlTmp + "                                 Produto = " + MSqlStr(Produto) + Chr(13)
            SqlTmp = SqlTmp + "                                 AND " + Chr(13)
            SqlTmp = SqlTmp + "                                 Empresa = " + MSqlStr(Empresa) + Chr(13)
            SqlTmp = SqlTmp + "                                 )" + Chr(13)
            If TabelaExiste(TblEstMovimento + "Mor") = True Then
                '************************************************************************************************************************
                SqlTmp = SqlTmp + "             UNION ALL" + Chr(13)
                '************************************************************************************************************************
                SqlTmp = SqlTmp + "             SELECT " + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Data AS Data," + Chr(13)
                SqlTmp = SqlTmp + "             EstMovimentoTipo.Codigo AS Codigo," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Registro AS Registro," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Gems AS Gems," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Inicial AS Inicial," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.InicialCM AS InicialCM," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.InicialTotal AS InicialTotal," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Final AS Final," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.FinalCM AS FinalCM," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.FinalTotal AS FinalTotal" + Chr(13)
                SqlTmp = SqlTmp + "             FROM  " + TblEstMovimento + "Mor,EstMovimentoTipo " + Chr(13)
                SqlTmp = SqlTmp + "             WHERE " + TblEstMovimento + "Mor.Tipo = EstMovimentoTipo.Tipo " + Chr(13)
                SqlTmp = SqlTmp + "             AND   " + TblEstMovimento + "Mor.Produto = " + MSqlStr(Produto) + Chr(13)
                SqlTmp = SqlTmp + "             AND   " + TblEstMovimento + "Mor.Empresa = " + MSqlStr(Empresa) + Chr(13)
                SqlTmp = SqlTmp + "             AND   " + TblEstMovimento + "Mor.Data IN(" + Chr(13)
                SqlTmp = SqlTmp + "                                     SELECT MAX(Data)" + Chr(13)
                SqlTmp = SqlTmp + "                                     FROM " + Chr(13)
                SqlTmp = SqlTmp + "                                     " + TblEstMovimento + "Mor " + Chr(13)
                SqlTmp = SqlTmp + "                                     WHERE " + Chr(13)
                SqlTmp = SqlTmp + "                                     Data <" + MSqlDat(Data) + Chr(13)
                SqlTmp = SqlTmp + "                                     AND " + Chr(13)
                SqlTmp = SqlTmp + "                                     Produto = " + MSqlStr(Produto) + Chr(13)
                SqlTmp = SqlTmp + "                                     AND " + Chr(13)
                SqlTmp = SqlTmp + "                                     Empresa = " + MSqlStr(Empresa) + Chr(13)
                SqlTmp = SqlTmp + "                                    )" + Chr(13)
            End If
            SqlTmp = SqlTmp + "            )" + Chr(13)
            '************************************************************************************************************************
            SqlTmp = SqlTmp + "       ORDER BY Data DESC,Codigo DESC,Registro DESC,Gems DESC" + Chr(13)
            '************************************************************************************************************************
            SqlTmp = SqlTmp + "      )" + Chr(13)
            SqlTmp = SqlTmp + " WHERE " + Chr(13)
            SqlTmp = SqlTmp + " ROWNUM = 1"
            Set TblConsVerEstoque = AbreTabela.SqlSELECT(SqlTmp)
            '************************************************************************************************************************
            If TblConsVerEstoque.EOF Then
                '************************************************************************************************************************
                EstoqueData = "00/00/0000"
                '************************************************************************************************************************
                EstoqueDataIni = "00/00/0000"
                EstoqueIniQtd = 0
                EstoqueIniUni = 0
                EstoqueIniVlr = 0
                '************************************************************************************************************************
            Else
                '************************************************************************************************************************
                EstoqueData = Format(TblConsVerEstoque("Data"), "DD/MM/YYYY")
                '************************************************************************************************************************
                EstoqueDataIni = Format(TblConsVerEstoque("Data"), "DD/MM/YYYY")
                If CDate(TblConsVerEstoque("Data")) > CDate(Data) Then
                    EstoqueIniQtd = TblConsVerEstoque("Inicial")
                    EstoqueIniUni = TblConsVerEstoque("InicialCM")
                    EstoqueIniVlr = TblConsVerEstoque("InicialTotal")
                Else
                    EstoqueIniQtd = TblConsVerEstoque("Final")
                    EstoqueIniUni = TblConsVerEstoque("FinalCM")
                    EstoqueIniVlr = TblConsVerEstoque("FinalTotal")
                End If
                '************************************************************************************************************************
            End If
            '************************************************************************************************************************
            Set TblConsVerEstoque = Nothing
            '************************************************************************************************************************
        Else
            SqlTmp = " SELECT " + Chr(13)
            SqlTmp = SqlTmp + " Data, Final,FinalCM,FinalTotal " + Chr(13)
            '************************************************************************************************************************
            SqlTmp = SqlTmp + " FROM (" + Chr(13)
            '************************************************************************************************************************
            SqlTmp = SqlTmp + "       SELECT *" + Chr(13)
            SqlTmp = SqlTmp + "       FROM (" + Chr(13)
            SqlTmp = SqlTmp + "             SELECT " + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Data AS Data," + Chr(13)
            SqlTmp = SqlTmp + "             EstMovimentoTipo.Codigo AS Codigo," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Registro AS Registro," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Gems AS Gems," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Final AS Final," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".FinalCM AS FinalCM," + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".FinalTotal AS FinalTotal " + Chr(13)
            SqlTmp = SqlTmp + "             FROM " + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ",EstMovimentoTipo " + Chr(13)
            SqlTmp = SqlTmp + "             WHERE " + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Tipo = EstMovimentoTipo.Tipo " + Chr(13)
            SqlTmp = SqlTmp + "             AND " + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Produto = " + MSqlStr(Produto) + Chr(13)
            SqlTmp = SqlTmp + "             AND " + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Empresa = " + MSqlStr(Empresa) + Chr(13)
            SqlTmp = SqlTmp + "             AND " + Chr(13)
            SqlTmp = SqlTmp + "             " + TblEstMovimento + ".Data IN(" + Chr(13)
            SqlTmp = SqlTmp + "                                 SELECT MAX(Data)" + Chr(13)
            SqlTmp = SqlTmp + "                                 FROM " + Chr(13)
            SqlTmp = SqlTmp + "                                 " + TblEstMovimento + " " + Chr(13)
            SqlTmp = SqlTmp + "                                 WHERE " + Chr(13)
            SqlTmp = SqlTmp + "                                 Data <=" + MSqlDat(Data) + Chr(13)
            SqlTmp = SqlTmp + "                                 AND " + Chr(13)
            SqlTmp = SqlTmp + "                                 Produto = " + MSqlStr(Produto) + Chr(13)
            SqlTmp = SqlTmp + "                                 AND " + Chr(13)
            SqlTmp = SqlTmp + "                                 Empresa = " + MSqlStr(Empresa) + Chr(13)
            SqlTmp = SqlTmp + "                                 )" + Chr(13)
            If TabelaExiste(TblEstMovimento + "Mor") = True Then
                '************************************************************************************************************************
                SqlTmp = SqlTmp + "             UNION ALL" + Chr(13)
                '************************************************************************************************************************
                SqlTmp = SqlTmp + "             SELECT " + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Data AS Data," + Chr(13)
                SqlTmp = SqlTmp + "             EstMovimentoTipo.Codigo AS Codigo," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Registro AS Registro," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Gems AS Gems," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Final AS Final," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.FinalCM AS FinalCM," + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.FinalTotal AS FinalTotal " + Chr(13)
                SqlTmp = SqlTmp + "             FROM " + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor,EstMovimentoTipo " + Chr(13)
                SqlTmp = SqlTmp + "             WHERE " + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Tipo = EstMovimentoTipo.Tipo " + Chr(13)
                SqlTmp = SqlTmp + "             AND " + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Produto = " + MSqlStr(Produto) + Chr(13)
                SqlTmp = SqlTmp + "             AND " + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Empresa = " + MSqlStr(Empresa) + Chr(13)
                SqlTmp = SqlTmp + "             AND " + Chr(13)
                SqlTmp = SqlTmp + "             " + TblEstMovimento + "Mor.Data IN(" + Chr(13)
                SqlTmp = SqlTmp + "                                     SELECT MAX(Data)" + Chr(13)
                SqlTmp = SqlTmp + "                                     FROM " + Chr(13)
                SqlTmp = SqlTmp + "                                     " + TblEstMovimento + "Mor " + Chr(13)
                SqlTmp = SqlTmp + "                                     WHERE " + Chr(13)
                SqlTmp = SqlTmp + "                                     Data <=" + MSqlDat(Data) + Chr(13)
                SqlTmp = SqlTmp + "                                     AND " + Chr(13)
                SqlTmp = SqlTmp + "                                     Produto = " + MSqlStr(Produto) + Chr(13)
                SqlTmp = SqlTmp + "                                     AND " + Chr(13)
                SqlTmp = SqlTmp + "                                     Empresa = " + MSqlStr(Empresa) + Chr(13)
                SqlTmp = SqlTmp + "                                    )" + Chr(13)
            End If
            SqlTmp = SqlTmp + "            )" + Chr(13)
            '************************************************************************************************************************
            SqlTmp = SqlTmp + "       ORDER BY Data DESC,Codigo DESC,Registro DESC,Gems DESC " + Chr(13)
            '************************************************************************************************************************
            SqlTmp = SqlTmp + "      )" + Chr(13)
            SqlTmp = SqlTmp + " WHERE " + Chr(13)
            SqlTmp = SqlTmp + " ROWNUM = 1"
            Set TblConsVerEstoque = AbreTabela.SqlSELECT(SqlTmp)
            '************************************************************************************************************************
            If TblConsVerEstoque.EOF Then
                '************************************************************************************************************************
                EstoqueData = "00/00/0000"
                '************************************************************************************************************************
                EstoqueDataFin = "00/00/0000"
                EstoqueFimQtd = 0
                EstoqueFimUni = 0
                EstoqueFimVlr = 0
                '************************************************************************************************************************
            Else
                '************************************************************************************************************************
                EstoqueData = Format(TblConsVerEstoque("Data"), "DD/MM/YYYY")
                '************************************************************************************************************************
                EstoqueDataFin = Format(TblConsVerEstoque("Data"), "DD/MM/YYYY")
                EstoqueFimQtd = TblConsVerEstoque("Final")
                EstoqueFimUni = TblConsVerEstoque("FinalCM")
                EstoqueFimVlr = TblConsVerEstoque("FinalTotal")
                '************************************************************************************************************************
            End If
            '************************************************************************************************************************
            Set TblConsVerEstoque = Nothing
    End If
End Function
Function EstoqueSintetico(ByVal Empresa As String, ByVal Produto As String, ByVal Data As Date, ByVal Estoque As Double, Optional ByVal Balancete As Boolean)
        '************************************************************************************************************************
        SqlTmp = " SELECT Codigo FROM CadProdutoEstoque"
        Set TblConsSintetico = AbreTabela.SqlSELECT(SqlTmp)
        '************************************************************************************************************************
        If TblConsSintetico.EOF Then
            SqlTmp = " INSERT Into CadProdutoEstoque(" + Chr(13)
            SqlTmp = SqlTmp + " Codigo," + Chr(13)
            For Empr = 1 To 99
                SqlTmp = SqlTmp + " Empresa" + MFormat(Empr, "##") + "," + Chr(13)
            Next Empr
            SqlTmp = SqlTmp + " Total" + ")" + Chr(13)
            SqlTmp = SqlTmp + " VALUES (" + Chr(13)
            SqlTmp = SqlTmp + MSqlStr(Produto) + "," + Chr(13)
            For Empr = 1 To 99
                SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)
            Next Empr
            SqlTmp = SqlTmp + MSqlNum(0) + ")"
            AbreTabela.SqlSELECT (SqlTmp)
        End If
        Set TblConsSintetico = Nothing
        '************************************************************************************************************************
        SqlTmp = " UPDATE CadProdutoEstoque SET" + Chr(13)
        SqlTmp = SqlTmp + " Empresa" + Empresa + " = " + MSqlNum(Estoque) + Chr(13)
        SqlTmp = SqlTmp + " WHERE " + Chr(13)
        SqlTmp = SqlTmp + " Codigo = " + MSqlStr(Produto) + Chr(13)
        AbreTabela.SqlSELECT (SqlTmp)
        '************************************************************************************************************************
        SqlTmp = " UPDATE CadProdutoEstoque SET" + Chr(13)
        SqlTmp = SqlTmp + " Total "
        For Empr = 1 To 99
            If Empr = 1 Then
               SqlTmp = SqlTmp + " = NVL(Empresa" + MFormat(Empr, "##") + ",0)" + Chr(13)
            Else
               SqlTmp = SqlTmp + " + NVL(Empresa" + MFormat(Empr, "##") + ",0)" + Chr(13)
            End If
        Next Empr
        SqlTmp = SqlTmp + " WHERE " + Chr(13)
        SqlTmp = SqlTmp + " Codigo = " + MSqlStr(Produto) + Chr(13)
        AbreTabela.SqlSELECT (SqlTmp)
        '************************************************************************************************************************
        If Balancete = False Then Exit Function
        '************************************************************************************************************************
        AA = MFormat(1, "##")
        SqlTmp = " SELECT Produto FROM EstMovBal" + Chr(13)
        SqlTmp = SqlTmp + " WHERE " + Chr(13)
        SqlTmp = SqlTmp + " Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + " AND" + Chr(13)
        SqlTmp = SqlTmp + " Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + " AND" + Chr(13)
        SqlTmp = SqlTmp + " Data = " + MSqlDat(Data) + Chr(13)
        Set TblConsSintetico = AbreTabela.SqlSELECT(SqlTmp)
        '************************************************************************************************************************
        If TblConsSintetico.EOF Then
            SqlTmp = " INSERT INTO EstMovBal (" + Chr(13)
            SqlTmp = SqlTmp + " Empresa," + Chr(13)
            SqlTmp = SqlTmp + " Produto," + Chr(13)
            SqlTmp = SqlTmp + " Data," + Chr(13)
            SqlTmp = SqlTmp + " Inicial," + Chr(13)
            SqlTmp = SqlTmp + " InicialCm," + Chr(13)
            SqlTmp = SqlTmp + " InicialTotal," + Chr(13)
            SqlTmp = SqlTmp + " ComQuantidade," + Chr(13)
            SqlTmp = SqlTmp + " ComUnitario," + Chr(13)
            SqlTmp = SqlTmp + " ComTotal," + Chr(13)
            SqlTmp = SqlTmp + " ComIpi," + Chr(13)
            SqlTmp = SqlTmp + " ComIcms," + Chr(13)
            SqlTmp = SqlTmp + " ComSegFrete," + Chr(13)
            SqlTmp = SqlTmp + " ComPisCofins," + Chr(13)
            SqlTmp = SqlTmp + " ComCustoUnit," + Chr(13)
            SqlTmp = SqlTmp + " ComCustoTotal," + Chr(13)
            SqlTmp = SqlTmp + " EntQuantidade," + Chr(13)
            SqlTmp = SqlTmp + " EntUnitario," + Chr(13)
            SqlTmp = SqlTmp + " EntTotal," + Chr(13)
            SqlTmp = SqlTmp + " VenQuantidade," + Chr(13)
            SqlTmp = SqlTmp + " VenUnitario," + Chr(13)
            SqlTmp = SqlTmp + " VenTotal," + Chr(13)
            SqlTmp = SqlTmp + " VenCusto," + Chr(13)
            SqlTmp = SqlTmp + " VenCustoTotal," + Chr(13)
            SqlTmp = SqlTmp + " SaiQuantidade," + Chr(13)
            SqlTmp = SqlTmp + " SaiUnitario," + Chr(13)
            SqlTmp = SqlTmp + " SaiTotal," + Chr(13)
            SqlTmp = SqlTmp + " DifQuantidade," + Chr(13)
            SqlTmp = SqlTmp + " DifUnitario," + Chr(13)
            SqlTmp = SqlTmp + " DifTotal," + Chr(13)
            SqlTmp = SqlTmp + " Final," + Chr(13)
            SqlTmp = SqlTmp + " FinalCm," + Chr(13)
            SqlTmp = SqlTmp + " FinalTotal)" + Chr(13)
            SqlTmp = SqlTmp + " VALUES (" + Chr(13)
            SqlTmp = SqlTmp + " " + MSqlStr(Empresa) + "," + Chr(13)           ' Empresa
            SqlTmp = SqlTmp + " " + MSqlStr(Produto) + "," + Chr(13)           ' Produto
            SqlTmp = SqlTmp + " " + MSqlDat(Data) + "," + Chr(13)              ' Data
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' Inicial
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' InicialCm
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' InicialTotal
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' ComQuantidade
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' ComUnitario
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' ComTotal
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' ComIpi
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' ComIcms
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' ComSegFrete
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' ComPisCofins
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' ComCustoUnit
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' ComCustoTotal
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' EntQuantidade
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' EntUnitario
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' EntTotal
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' VenQuantidade
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' VenUnitario
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' VenTotal
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' VenCusto
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' VenCustoTotal
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' SaiQuantidade
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' SaiUnitario
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' SaiTotal
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' DifQuantidade
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' DifUnitario
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' DifTotal
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' Final
            SqlTmp = SqlTmp + MSqlNum(0) + "," + Chr(13)                       ' FinalCm
            SqlTmp = SqlTmp + MSqlNum(0) + ")" + Chr(13)                       ' FinalTotal
            AbreTabela.SqlSELECT (SqlTmp)
        End If
        Set TblConsSintetico = Nothing
        '************************************************************************************************************************
        SqlTmp = " UPDATE EstMovBal SET" + Chr(13)
        SqlTmp = SqlTmp + " ComQuantidade = (SELECT NVL(SUM(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                   WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                   AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                   AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                   AND   Tipo IN " + PSqlIn("Compras,Entr.Bonif") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " ComUnitario   = (SELECT NVL(SUM(Quantidade*Unitario)/Sum(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Compras,Entr.Bonif") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " ComTotal      = (SELECT NVL(SUM(Quantidade*Unitario),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Compras,Entr.Bonif") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " ComIpi        = (SELECT NVL(SUM(Ipi),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Compras,Entr.Bonif") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " ComIcms       = (SELECT NVL(SUM(Icms),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Compras,Entr.Bonif") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " ComSegFrete   = (SELECT NVL(SUM(SegFrete),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Compras,Entr.Bonif") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " ComPisCofins  = (SELECT NVL(SUM(Piscofins),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Compras,Entr.Bonif") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " ComCustoUnit  = (SELECT NVL(SUM(CustoTotal)/Sum(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Compras,Entr.Bonif") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " ComCustoTotal = (SELECT NVL(SUM(CustoTotal),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Compras,Entr.Bonif") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " EntQuantidade = (SELECT NVL(SUM(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Entr.Dvs,Tr.Entrada") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " EntUnitario   = (SELECT NVL(SUM(Quantidade*Unitario)/Sum(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Entr.Dvs,Tr.Entrada") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " EntTotal      = (SELECT NVL(SUM(Quantidade*Unitario),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Entr.Dvs,Tr.Entrada") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " VenQuantidade = (SELECT NVL(SUM(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("SAIDA.FAT") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " VenUnitario   = (SELECT NVL(SUM(Quantidade*Unitario)/Sum(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("SAIDA.FAT") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " VenTotal      = (SELECT NVL(SUM(Quantidade*Unitario),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("SAIDA.FAT") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " VenCusto      = (SELECT NVL(SUM(CustoTotal)/Sum(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("SAIDA.FAT") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " VenCustoTotal = (SELECT NVL(SUM(CustoTotal),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("SAIDA.FAT") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " SaiQuantidade = (SELECT NVL(SUM(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Devolução,Saida.Dir,Saida.Dvs,Tr.Saida") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " SaiUnitario   = (SELECT NVL(SUM(Quantidade*Unitario)/Sum(Quantidade),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Devolução,Saida.Dir,Saida.Dvs,Tr.Saida") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " SaiTotal      = (SELECT NVL(SUM(Quantidade*Unitario),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Devolução,Saida.Dir,Saida.Dvs,Tr.Saida") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " DifQuantidade = (SELECT NVL((SUM(Quantidade)-Sum(Inicial)),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Inventario") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " DifUnitario   = (SELECT NVL((SUM((Quantidade-Inicial)*Unitario)) / DECODE((SUM(Quantidade)-Sum(Inicial)),0,1,(SUM(Quantidade)-Sum(Inicial))),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Inventario") + Chr(13)
        SqlTmp = SqlTmp + "                 )," + Chr(13)
        SqlTmp = SqlTmp + " DifTotal      = (SELECT NVL(SUM((Quantidade-Inicial)*Unitario),0) FROM EstMovimento" + Chr(13)
        SqlTmp = SqlTmp + "                  WHERE Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Data = " + MSqlDat(Data) + Chr(13)
        SqlTmp = SqlTmp + "                  AND   Tipo IN " + PSqlIn("Inventario") + Chr(13)
        SqlTmp = SqlTmp + "                  )" + Chr(13)
        SqlTmp = SqlTmp + " WHERE" + Chr(13)
        SqlTmp = SqlTmp + " Produto = " + MSqlStr(Produto) + Chr(13)
        SqlTmp = SqlTmp + " AND" + Chr(13)
        SqlTmp = SqlTmp + " Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + " AND" + Chr(13)
        SqlTmp = SqlTmp + " Data = " + MSqlDat(Data)
        AbreTabela.SqlSELECT (SqlTmp)
        Set TblConsSintetico = Nothing
        '************************************************************************************************************************
End Function
Function EstoqueSinteticoAjustar(ByVal Empresa As String, ByVal DataInicial As Date)
      Dim DataBase As Date
      Dim SQLAjs As String
      SQLAjs = " SELECT Produto FROM EstMovBal " + Chr(13)
      SQLAjs = SQLAjs + " WHERE " + Chr(13)
      SQLAjs = SQLAjs + " Empresa = " + MSqlStr(Empresa) + Chr(13)
      SQLAjs = SQLAjs + " AND " + Chr(13)
      SQLAjs = SQLAjs + " Data >= " + MSqlDat(DataInicial) + Chr(13)
      SQLAjs = SQLAjs + " GROUP BY Produto"
      Set TblConsSinteticoAjustar = AbreTabela.SqlSELECT(SQLAjs)
      If Not (TblConsSinteticoAjustar.EOF) Then
         TblConsSinteticoAjustar.MoveFirst
         While Not (TblConsSinteticoAjustar.EOF)
            Produto = TblConsSinteticoAjustar("Produto")
            DataBase = DataInicial
            '************************************************************************************************************************
            While (DataBase <= Date)
                '************************************************************************************************************************
                SQLAjs = " SELECT Produto FROM EstMovBal" + Chr(13)
                SQLAjs = SQLAjs + " WHERE " + Chr(13)
                SQLAjs = SQLAjs + " Empresa = " + MSqlStr(Empresa) + Chr(13)
                SQLAjs = SQLAjs + " AND" + Chr(13)
                SQLAjs = SQLAjs + " Produto = " + MSqlStr(Produto) + Chr(13)
                SQLAjs = SQLAjs + " AND" + Chr(13)
                SQLAjs = SQLAjs + " Data = " + MSqlDat(DataBase) + Chr(13)
                Set TblConsSintetico = AbreTabela.SqlSELECT(SQLAjs)
                '************************************************************************************************************************
                If TblConsSintetico.EOF Then
                    SQLAjs = " INSERT INTO EstMovBal (" + Chr(13)
                    SQLAjs = SQLAjs + " Empresa," + Chr(13)
                    SQLAjs = SQLAjs + " Produto," + Chr(13)
                    SQLAjs = SQLAjs + " Data," + Chr(13)
                    SQLAjs = SQLAjs + " Inicial," + Chr(13)
                    SQLAjs = SQLAjs + " InicialCm," + Chr(13)
                    SQLAjs = SQLAjs + " InicialTotal," + Chr(13)
                    SQLAjs = SQLAjs + " ComQuantidade," + Chr(13)
                    SQLAjs = SQLAjs + " ComUnitario," + Chr(13)
                    SQLAjs = SQLAjs + " ComTotal," + Chr(13)
                    SQLAjs = SQLAjs + " ComIpi," + Chr(13)
                    SQLAjs = SQLAjs + " ComIcms," + Chr(13)
                    SQLAjs = SQLAjs + " ComSegFrete," + Chr(13)
                    SQLAjs = SQLAjs + " ComPisCofins," + Chr(13)
                    SQLAjs = SQLAjs + " ComCustoUnit," + Chr(13)
                    SQLAjs = SQLAjs + " ComCustoTotal," + Chr(13)
                    SQLAjs = SQLAjs + " EntQuantidade," + Chr(13)
                    SQLAjs = SQLAjs + " EntUnitario," + Chr(13)
                    SQLAjs = SQLAjs + " EntTotal," + Chr(13)
                    SQLAjs = SQLAjs + " VenQuantidade," + Chr(13)
                    SQLAjs = SQLAjs + " VenUnitario," + Chr(13)
                    SQLAjs = SQLAjs + " VenTotal," + Chr(13)
                    SQLAjs = SQLAjs + " VenCusto," + Chr(13)
                    SQLAjs = SQLAjs + " VenCustoTotal," + Chr(13)
                    SQLAjs = SQLAjs + " SaiQuantidade," + Chr(13)
                    SQLAjs = SQLAjs + " SaiUnitario," + Chr(13)
                    SQLAjs = SQLAjs + " SaiTotal," + Chr(13)
                    SQLAjs = SQLAjs + " DifQuantidade," + Chr(13)
                    SQLAjs = SQLAjs + " DifUnitario," + Chr(13)
                    SQLAjs = SQLAjs + " DifTotal," + Chr(13)
                    SQLAjs = SQLAjs + " Final," + Chr(13)
                    SQLAjs = SQLAjs + " FinalCm," + Chr(13)
                    SQLAjs = SQLAjs + " FinalTotal)" + Chr(13)
                    SQLAjs = SQLAjs + " VALUES (" + Chr(13)
                    SQLAjs = SQLAjs + " " + MSqlStr(Empresa) + "," + Chr(13)           ' Empresa
                    SQLAjs = SQLAjs + " " + MSqlStr(Produto) + "," + Chr(13)           ' Produto
                    SQLAjs = SQLAjs + " " + MSqlDat(DataBase) + "," + Chr(13)          ' Data
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' Inicial
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' InicialCm
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' InicialTotal
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' ComQuantidade
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' ComUnitario
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' ComTotal
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' ComIpi
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' ComIcms
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' ComSegFrete
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' ComPisCofins
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' ComCustoUnit
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' ComCustoTotal
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' EntQuantidade
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' EntUnitario
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' EntTotal
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' VenQuantidade
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' VenUnitario
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' VenTotal
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' VenCusto
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' VenCustoTotal
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' SaiQuantidade
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' SaiUnitario
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' SaiTotal
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' DifQuantidade
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' DifUnitario
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' DifTotal
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' Final
                    SQLAjs = SQLAjs + MSqlNum(0) + "," + Chr(13)                       ' FinalCm
                    SQLAjs = SQLAjs + MSqlNum(0) + ")" + Chr(13)                       ' FinalTotal
                    AbreTabela.SqlSELECT (SQLAjs)
                End If
                '********************************************************************************************************************
                Call VerEstoque("EstMovimento", Empresa, Produto, Format(DataBase, "DD/MM/YYYY"), "Inicial")
                '************************************************************************************************************************
                SQLAjs = " UPDATE EstMovBal SET" + Chr(13)
                SQLAjs = SQLAjs + " Inicial = " + MSqlNum(EstoqueIniQtd) + "," + Chr(13)
                SQLAjs = SQLAjs + " InicialCm = " + MSqlNum(EstoqueIniUni) + "," + Chr(13)
                SQLAjs = SQLAjs + " InicialTotal = " + MSqlNum(EstoqueFimVlr) + "," + Chr(13)
                '************************************************************************************************************************
                Call VerEstoque("EstMovimento", Empresa, Produto, Format(DataBase, "DD/MM/YYYY"), "Final")
                '************************************************************************************************************************
                SQLAjs = SQLAjs + " Final = " + MSqlNum(EstoqueFimQtd) + "," + Chr(13)
                SQLAjs = SQLAjs + " FinalCm = " + MSqlNum(EstoqueFimUni) + "," + Chr(13)
                SQLAjs = SQLAjs + " FinalTotal = " + MSqlNum(EstoqueFimVlr) + " " + Chr(13)
                SQLAjs = SQLAjs + " WHERE" + Chr(13)
                SQLAjs = SQLAjs + " Produto = " + MSqlStr(Produto) + Chr(13)
                SQLAjs = SQLAjs + " AND" + Chr(13)
                SQLAjs = SQLAjs + " Empresa = " + MSqlStr(Empresa) + Chr(13)
                SQLAjs = SQLAjs + " AND" + Chr(13)
                SQLAjs = SQLAjs + " Data = " + MSqlDat(DataBase)
                AbreTabela.SqlSELECT (SQLAjs)
                '********************************************************************************************************************
                DataBase = DataBase + 1
            Wend
            TblConsSinteticoAjustar.MoveNext
         Wend
      End If
      Set TblConsSinteticoAjustar = Nothing
End Function
Function AjustarEstoque(ByVal TblEstMovimento As String, ByVal Empresa As String, ByVal Produto As String, ByVal Data As String)
            EstoqueEmpresa = Empresa
            EstoqueProduto = Produto
            EstoqueDataBase = Data
            '********************************************************************************************************************
            Call VerEstoque(TblEstMovimento, EstoqueEmpresa, EstoqueProduto, EstoqueDataBase, "Inicial")
            '********************************************************************************************************************
            Saldo = EstoqueIniQtd
            SaldoCM = EstoqueIniUni
            SaldoTotal = EstoqueIniVlr
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".ROWID AS PosROWID," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Empresa AS Empresa," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Data AS Data," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Registro AS Registro," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Gems AS Gems," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Produto AS Produto," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Tipo AS Tipo," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Quantidade AS Quantidade," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Unitario AS Unitario," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Custo AS Custo " + Chr(13)
            SQL = SQL + " FROM  " + TblEstMovimento + ",EstMovimentoTipo " + Chr(13)
            SQL = SQL + " WHERE " + TblEstMovimento + ".Tipo = EstMovimentoTipo.Tipo " + Chr(13)
            SQL = SQL + " AND   " + TblEstMovimento + ".Empresa =" + MSqlStr(EstoqueEmpresa) + Chr(13)
            SQL = SQL + " AND   " + TblEstMovimento + ".Produto = " + MSqlStr(EstoqueProduto) + Chr(13)
            SQL = SQL + " AND   " + TblEstMovimento + ".Data >= " + MSqlDat(EstoqueDataBase)
            SQL = SQL + " ORDER BY  " + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Empresa ," + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Data ," + Chr(13)
            SQL = SQL + "  EstMovimentoTipo.Codigo, " + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Gems, " + Chr(13)
            SQL = SQL + " " + TblEstMovimento + ".Registro"
            Set TblConsMov = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsMov.EOF) Then
                TblConsMov.MoveFirst
                '****************************************************************************************************************
                SaldoIni = Saldo
                SaldoIniCM = SaldoCM
                SaldoIniTotal = SaldoTotal
                '****************************************************************************************************************
                While Not (TblConsMov.EOF)
                    PosEmp = TblConsMov("Empresa")
                    PosDat = TblConsMov("Data")
                    PosTipo = TblConsMov("Tipo")
                    PosGems = TblConsMov("Gems")
                    PosReg = TblConsMov("Registro")
                    PosROWID = TblConsMov("PosROWID")
                    '************************************************************************************************************
                    Tipo = TblConsMov("Tipo")
                    '************************************************************************************************************
                    Quantidade = TblConsMov("Quantidade")
                    '************************************************************************************************************
                    If Tipo = "COMPRAS" Then
                        SaldoAnt = Saldo
                        Saldo = Saldo + Quantidade
                        Unitario = TblConsMov("Unitario")
                        Custo = TblConsMov("Custo")
                        If SaldoAnt > 0 Then
                            CustoTotal = Quantidade * Custo
                            SaldoTotal = SaldoTotal + CustoTotal
                            SaldoCM = SaldoTotal / Saldo
                        Else
                            CustoTotal = Quantidade * Custo
                            SaldoTotal = Saldo * Custo
                            SaldoCM = Custo
                        End If
                    End If
                    If Tipo = "ENTR.BONIF" Then
                        SaldoAnt = Saldo
                        Saldo = Saldo + Quantidade
                        Unitario = TblConsMov("Unitario")
                        Custo = TblConsMov("Custo")
                        If SaldoAnt > 0 Then
                            CustoTotal = Quantidade * Custo
                            SaldoTotal = SaldoTotal + 0
                            SaldoCM = SaldoTotal / Saldo
                        Else
                            CustoTotal = Quantidade * Custo
                            SaldoTotal = Saldo * Custo
                            SaldoCM = Custo
                        End If
                    End If
                    If Tipo = "TR.ENTRADA" Or Tipo = "ENTR.DVS" Then
                        SaldoAnt = Saldo
                        Saldo = Saldo + Quantidade
                        Unitario = TblConsMov("Unitario")
                        Custo = SaldoCM
                        If SaldoAnt > 0 Then
                            CustoTotal = Quantidade * Custo
                            SaldoTotal = SaldoTotal + CustoTotal
                            SaldoCM = SaldoTotal / Saldo
                        Else
                            CustoTotal = Quantidade * Unitario
                            SaldoTotal = Saldo * Unitario
                            SaldoCM = Unitario
                        End If
                    End If
                    If Tipo = "INVENTARIO" Then
                        Saldo = Quantidade
                        Unitario = TblConsMov("Unitario")
                        Custo = TblConsMov("Unitario")
                        If Saldo > 0 Then
                            CustoTotal = Quantidade * Custo
                            SaldoTotal = Custo * Quantidade
                            SaldoCM = SaldoTotal / Saldo
                        Else
                            CustoTotal = 0
                            SaldoTotal = 0
                            SaldoCM = 0
                        End If
                    End If
                    If Tipo = "SAIDA.FAT" Or Tipo = "SAIDA.DIR" Then
                        Saldo = Saldo - Quantidade
                        Unitario = TblConsMov("Unitario")
                        Custo = TblConsMov("Unitario")
                        CustoTotal = Quantidade * Custo
                        SaldoTotal = Saldo * Custo
                        SaldoCM = Custo
                    End If
                    If Tipo = "TR.SAIDA" Or Tipo = "SAIDA.DVS" Or Tipo = "DEVOLUÇÃO" Then
                        Saldo = Saldo - Quantidade
                        Unitario = TblConsMov("Unitario")
                        Custo = Abs(SaldoCM)
                        CustoTotal = Quantidade * Custo
                        SaldoTotal = Saldo * Custo
                        SaldoCM = Custo
                    End If
                    '************************************************************************************************************
                    SQL = "UPDATE " + TblEstMovimento + " SET " + Chr(13)
                    SQL = SQL + " Registro  = " + MSqlStr(PSqlRegTimer) + "," + Chr(13)
                    SQL = SQL + " Inicial = " + MSqlNum(SaldoIni) + "," + Chr(13)
                    SQL = SQL + " InicialCM = " + MSqlNum(MFormat(SaldoIniCM, "99999999999#.####")) + "," + Chr(13)
                    SQL = SQL + " InicialTotal = " + MSqlNum(MFormat(SaldoIniTotal, "99999999999#.####")) + "," + Chr(13)
                    SQL = SQL + " Unitario = " + MSqlNum(MFormat(Unitario, "99999999999#.####")) + "," + Chr(13)
                    SQL = SQL + " Custo = " + MSqlNum(MFormat(Custo, "99999999999#.####")) + "," + Chr(13)
                    SQL = SQL + " CustoTotal = " + MSqlNum(MFormat(CustoTotal, "99999999999#.####")) + "," + Chr(13)
                    '************************************************************************************************************
                    SQL = SQL + " Final = " + MSqlNum(Saldo) + "," + Chr(13)
                    SQL = SQL + " FinalCM = " + MSqlNum(MFormat(SaldoCM, "99999999999#.####")) + "," + Chr(13)
                    SQL = SQL + " FinalTotal = " + MSqlNum(MFormat(SaldoTotal, "99999999999#.####")) + "," + Chr(13)
                    SQL = SQL + " CustoOk = " + MSqlStr("X") + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = " + MSqlStr(PosROWID)
                    '************************************************************************************************************
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SaldoIni = Saldo
                    SaldoIniCM = SaldoCM
                    SaldoIniTotal = SaldoTotal
                    '************************************************************************************************************
                    TblConsMov.MoveNext
                Wend
                Set TblConsMov = Nothing
            End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Function
 
