If (OpcaoVerificacao = "016" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE FATURAMENTO NOTA COM BASE X ALIQUOTA DIFERENTE DO ICMS
        '****************************************************************************
        SQL = "SELECT * FROM (" + Chr(13)
        SQL = SQL + " SELECT V.Registro AS Registro," + Chr(13)
        SQL = SQL + "  V.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "  V.DataPedido AS Data," + Chr(13)
        SQL = SQL + "  V.Nota AS Nota," + Chr(13)
        SQL = SQL + "  NVL(F.IcmsBase,0) AS BaseIcms," + Chr(13)
        SQL = SQL + "  NVL(F.Aliquota,0) AS Aliquota," + Chr(13)
        SQL = SQL + "  TRUNC(NVL(F.IcmsBase,0) * NVL(F.Aliquota,0) / 100,3) AS Calc," + Chr(13)
        SQL = SQL + "  TRUNC(NVL(F.IcmsImposto,0),3) AS ImpostoFiscais," + Chr(13)
        SQL = SQL + "  ABS(TRUNC(NVL(F.IcmsBase,0),2) * NVL(F.Aliquota,0) / 100 - NVL(F.IcmsImposto,0)) AS Diferenca" + Chr(13)
        SQL = SQL + " FROM VendaPedido        V," + Chr(13)
        SQL = SQL + "      VendaPedidoFiscais F" + Chr(13)
        SQL = SQL + "WHERE V.Registro = F.Registro" + Chr(13)
        SQL = SQL + "  AND V.Datapedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "  AND V.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "  AND V.EntSai = 'S' " + Chr(13)
        SQL = SQL + "  AND V.SituacaoDocFiscal = '00'" + Chr(13)
        SQL = SQL + "  AND V.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "  AND V.Registro IN (SELECT Registro FROM VendaPedidoItem where Diferimento <> 100)" + Chr(13)
        SQL = SQL + "  AND NVL(F.IcmsBase,0) * NVL(F.Aliquota,0) / 100 <> NVL(F.IcmsImposto,0)) A" + Chr(13)
        SQL = SQL + " WHERE DIFERENCA > '0.15'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE FATURAMENTO ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       Base_Icms   Alíquota   Base_Icms X Alíquota   Icms_Fiscais   Diferença                               "
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(Trim(TblCons("BaseIcms")) + Space(12), 12);
                Print #1, Left(Trim(TblCons("Aliquota")) + Space(11), 11);
                Print #1, Left(Trim(TblCons("Calc")) + Space(23), 23);
                Print #1, Left(Trim(TblCons("ImpostoFiscais")) + Space(15), 15);
                Print #1, Left(Trim(TblCons("Diferenca")) + Space(27), 27)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA, OCORRE DIVERGÊNCIA ENTRE O CÁLCULO BASE X ALÍQUOTA E O VALOR DO ICMS DA NOTA, VERIFIQUE!!!        "
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
    End If
    Set TblCons = Nothing
    Print #1,
    Print #1, Using("\" + Space(LstTamMax - 2) + "\", String(LstTamMax, "#"))
    If Lst = "018" Then
       Print #1, Tab(106);
       Print #1, Using(LstMas(6), Tot1) + " ";
       Print #1, Using(LstMas(7), Tot2) + " ";
       Print #1, Using(LstMas(7), Tot1 - Tot2)
       Print #1, Using("\" + Space(LstTamMax - 2) + "\", String(LstTamMax, "#"))
    End If
    Close
    RetVal = Shell("Notepad " + PastaLinner + "Video", vbMaximizedFocus)
   '***********************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Exit Sub
End Sub
Private Sub ListaFiltro_Click()
    ListaFiltro.ToolTipText = Trim(Left(ListaFiltro.List(ListaFiltro.ListIndex), 150))
    If (Left(ListaFiltro.Text, 2) = "19" Or Left(ListaFiltro.Text, 2) = "20") Then
        TxtDataFin.Visible = True
        TxtDataIni.Visible = True
        Label12.Visible = True
        Label11.Visible = True
        Label13.Visible = True
        TxtProd.Visible = True
        LblPeriodo.Visible = False
    Else
        TxtDataFin.Visible = False
        TxtDataIni.Visible = False
        Label12.Visible = False
        Label11.Visible = False
        Label13.Visible = False
        TxtProd.Visible = False
        LblPeriodo.Visible = True
    End If
End Sub
Private Sub Query001()
        SqlView = " SELECT  Empresa," + Chr(13)
        SqlView = SqlView + " Data," + Chr(13)
        SqlView = SqlView + " SUM(Total) AS LivEstInv_A," + Chr(13)
        SqlView = SqlView + " SUM(Estoque) AS LivEstMovimento_B," + Chr(13)
        SqlView = SqlView + " SUM(Total)-Sum(Estoque) AS Diferença" + Chr(13)
        SqlView = SqlView + " FROM (SELECT To_Number(Item.Registro) AS Registro," + Chr(13)
        SqlView = SqlView + "       Inv.Empresa AS Empresa," + Chr(13)
        SqlView = SqlView + "       Inv.Data AS Data," + Chr(13)
        SqlView = SqlView + "       SUM(Item.Total) AS Total," + Chr(13)
        SqlView = SqlView + "       0 AS Estoque" + Chr(13)
        SqlView = SqlView + "       FROM LivEstInvItem Item, LivEstInv Inv" + Chr(13)
        SqlView = SqlView + "       WHERE Item.Registro = Inv.Registro " + Chr(13)
        SqlView = SqlView + "       GROUP BY Inv.Empresa, Inv.Data, Item.Registro " + Chr(13)
        SqlView = SqlView + "       UNION ALL" + Chr(13)
        SqlView = SqlView + "       SELECT 0 AS Registro," + Chr(13)
        SqlView = SqlView + "       Empresa," + Chr(13)
        SqlView = SqlView + "       Data," + Chr(13)
        SqlView = SqlView + "       0 AS Total," + Chr(13)
        SqlView = SqlView + "       SUM (FinalTotal) AS Estoque" + Chr(13)
        SqlView = SqlView + "       FROM LivEstMovimento" + Chr(13)
        SqlView = SqlView + "       WHERE Tipo = 'INVENTARIO' " + Chr(13)
        SqlView = SqlView + "       GROUP BY Empresa, Data" + Chr(13)
        SqlView = SqlView + "      ) A" + Chr(13)
        SqlView = SqlView + " GROUP BY Empresa, Data" + Chr(13)
        SqlView = SqlView + " HAVING SUM(Total) <> SUM(Estoque)" + Chr(13)
        SqlView = SqlView + " ORDER BY Empresa, Data" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Empresa":           LstTam(AA) = 8:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Data":              LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "LivEstInv":         LstTam(AA) = 13:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "LivEstMovimento":   LstTam(AA) = 15:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Diferença":         LstTam(AA) = 13:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        LstItens = AA
End Sub
Private Sub Query002()
        SqlView = " SELECT V.Produto," + Chr(13)
        SqlView = SqlView + "        P.NomeComplementar AS Nome," + Chr(13)
        SqlView = SqlView + "        V.Ecf," + Chr(13)
        SqlView = SqlView + "        V.Estoque" + Chr(13)
        SqlView = SqlView + "   FROM (SELECT Produto," + Chr(13)
        SqlView = SqlView + "                SUM(Ecf) AS Ecf," + Chr(13)
        SqlView = SqlView + "                SUM(Estoque) AS Estoque" + Chr(13)
        SqlView = SqlView + "         FROM (SELECT Produto," + Chr(13)
        SqlView = SqlView + "                      SUM(Quantidade) AS Ecf," + Chr(13)
        SqlView = SqlView + "                      0 AS Estoque" + Chr(13)
        SqlView = SqlView + "               FROM  VendaEcfProd" + Chr(13)
        SqlView = SqlView + "               WHERE Registro IN" + Chr(13)
        SqlView = SqlView + "                                (SELECT Registro" + Chr(13)
        SqlView = SqlView + "                                 FROM  VendaEcf" + Chr(13)
        SqlView = SqlView + "                                 WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "                                 AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "                                )" + Chr(13)
        SqlView = SqlView + "               GROUP BY Produto" + Chr(13)
        SqlView = SqlView + "               UNION" + Chr(13)
        SqlView = SqlView + "               SELECT Produto," + Chr(13)
        SqlView = SqlView + "                      0 AS Ecf," + Chr(13)
        SqlView = SqlView + "                      SUM(Quantidade) AS Estoque" + Chr(13)
        SqlView = SqlView + "               FROM  LivEstMovimento" + Chr(13)
        SqlView = SqlView + "               WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "               AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "               AND   Gems IN" + Chr(13)
        SqlView = SqlView + "                            (SELECT Registro" + Chr(13)
        SqlView = SqlView + "                             FROM EstGems" + Chr(13)
        SqlView = SqlView + "                             WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "                             AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "                             AND   TipoGems = '7'" + Chr(13)
        SqlView = SqlView + "                             AND   DocumentoEspecie = 'MR'" + Chr(13)
        SqlView = SqlView + "                            )" + Chr(13)
        SqlView = SqlView + "               GROUP BY Produto" + Chr(13)
        SqlView = SqlView + "              ) A" + Chr(13)
        SqlView = SqlView + "         GROUP BY Produto" + Chr(13)
        SqlView = SqlView + "        ) V," + Chr(13)
        SqlView = SqlView + " CadProduto P" + Chr(13)
        SqlView = SqlView + " WHERE V.Produto = P.Codigo" + Chr(13)
        SqlView = SqlView + " AND   V.Ecf <> V.Estoque" + Chr(13)
        SqlView = SqlView + " ORDER BY P.Nome,V.Produto" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Produto":         LstTam(AA) = 8:      LstPos(AA) = "Center":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Nome":            LstTam(AA) = 60:     LstPos(AA) = "Left":          LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Ecf":             LstTam(AA) = 13:     LstPos(AA) = "Right":         LstMas(AA) = MRightSt("999.999.99#,###", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Estoque":         LstTam(AA) = 13:     LstPos(AA) = "Right":         LstMas(AA) = MRightSt("999.999.99#,###", LstTam(AA))
        LstItens = AA
End Sub
Private Sub Query003()
        SqlView = " SELECT V.Produto," + Chr(13)
        SqlView = SqlView + "        P.NomeComplementar AS Nome," + Chr(13)
        SqlView = SqlView + "        V.Ecf," + Chr(13)
        SqlView = SqlView + "        V.Estoque" + Chr(13)
        SqlView = SqlView + "   FROM (SELECT Produto," + Chr(13)
        SqlView = SqlView + "                SUM(Ecf) AS Ecf," + Chr(13)
        SqlView = SqlView + "                SUM(Estoque) AS Estoque" + Chr(13)
        SqlView = SqlView + "         FROM (" + Chr(13)
        SqlView = SqlView + "                SELECT Produto," + Chr(13)
        SqlView = SqlView + "                       SUM(Quantidade) AS Ecf," + Chr(13)
        SqlView = SqlView + "                       0 AS Estoque" + Chr(13)
        SqlView = SqlView + "                FROM  VendaEcfProd" + Chr(13)
        SqlView = SqlView + "                WHERE Registro IN" + Chr(13)
        SqlView = SqlView + "                                 (SELECT Registro" + Chr(13)
        SqlView = SqlView + "                                  FROM  VendaEcf" + Chr(13)
        SqlView = SqlView + "                                  WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "                                  AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "                                 )" + Chr(13)
        SqlView = SqlView + "                GROUP BY Produto" + Chr(13)
        SqlView = SqlView + "                UNION" + Chr(13)
        SqlView = SqlView + "                SELECT Produto," + Chr(13)
        SqlView = SqlView + "                       0 AS Ecf," + Chr(13)
        SqlView = SqlView + "                       SUM(Quantidade * Embalagem) AS Estoque" + Chr(13)
        SqlView = SqlView + "                 FROM  EstGemsItem" + Chr(13)
        SqlView = SqlView + "                 WHERE Registro IN" + Chr(13)
        SqlView = SqlView + "                                 (SELECT Registro" + Chr(13)
        SqlView = SqlView + "                                  FROM  EstGems" + Chr(13)
        SqlView = SqlView + "                                  WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "                                  AND   Data  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "                                  AND   TipoGems = '7'" + Chr(13)
        SqlView = SqlView + "                                  AND   DocumentoEspecie = 'MR'" + Chr(13)
        SqlView = SqlView + "                                 )" + Chr(13)
        SqlView = SqlView + "                 GROUP BY Produto" + Chr(13)
        SqlView = SqlView + "              ) A" + Chr(13)
        SqlView = SqlView + "         GROUP BY Produto" + Chr(13)
        SqlView = SqlView + "        ) V," + Chr(13)
        SqlView = SqlView + " CadProduto P" + Chr(13)
        SqlView = SqlView + " WHERE V.Produto = P.Codigo" + Chr(13)
        SqlView = SqlView + " AND   V.Ecf <> V.Estoque" + Chr(13)
        SqlView = SqlView + " ORDER BY P.Nome,V.Produto" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Produto":         LstTam(AA) = 8:      LstPos(AA) = "Center":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Nome":            LstTam(AA) = 60:     LstPos(AA) = "Left":          LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Ecf":             LstTam(AA) = 13:     LstPos(AA) = "Right":         LstMas(AA) = MRightSt("999.999.99#,###", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Estoque":         LstTam(AA) = 13:     LstPos(AA) = "Right":         LstMas(AA) = MRightSt("999.999.99#,###", LstTam(AA))
        LstItens = AA
End Sub
Private Sub Query004()
        SqlView = " SELECT Data," + Chr(13)
        SqlView = SqlView + "  SUM(FinalTotal) AS VrLiquido" + Chr(13)
        SqlView = SqlView + "  FROM LivEstMovimento" + Chr(13)
        SqlView = SqlView + "  WHERE Tipo = 'INVENTARIO'" + Chr(13)
        SqlView = SqlView + "  AND   Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "  GROUP BY Data" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Data":            LstTam(AA) = 20:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Vr.Liquido":      LstTam(AA) = 13:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        LstItens = AA
End Sub
Private Sub Query005()
        SqlView = " SELECT Gems," + Chr(13)
        SqlView = SqlView + "        Codigo," + Chr(13)
        SqlView = SqlView + "        Tipo," + Chr(13)
        SqlView = SqlView + "        LivEstMovimento," + Chr(13)
        SqlView = SqlView + "        EstGems," + Chr(13)
        SqlView = SqlView + "        LivEstMovimento - EstGems AS Diferenca" + Chr(13)
        SqlView = SqlView + " FROM (SELECT *" + Chr(13)
        SqlView = SqlView + "       FROM (SELECT Gems," + Chr(13)
        SqlView = SqlView + "                    Codigo," + Chr(13)
        SqlView = SqlView + "                    Tipo," + Chr(13)
        SqlView = SqlView + "                    SUM(Total) AS LivEstMovimento," + Chr(13)
        SqlView = SqlView + "                    SUM(EstGems) AS EstGems" + Chr(13)
        SqlView = SqlView + "             FROM (SELECT L.Gems," + Chr(13)
        SqlView = SqlView + "                          T.Codigo AS Codigo," + Chr(13)
        SqlView = SqlView + "                          L.Tipo AS Tipo," + Chr(13)
        SqlView = SqlView + "                          SUM(L.CustoTotal) AS Total," + Chr(13)
        SqlView = SqlView + "                          0 AS EstGems" + Chr(13)
        SqlView = SqlView + "                   FROM LivEstMovimento L," + Chr(13)
        SqlView = SqlView + "                        LivEstMovimentoTipo T" + Chr(13)
        SqlView = SqlView + "                   WHERE T.Codigo = '01'" + Chr(13)
        SqlView = SqlView + "                   AND   L.Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "                   AND   L.Data  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "                   AND   T.Tipo = L.Tipo" + Chr(13)
        SqlView = SqlView + "                   GROUP BY L.Gems," + Chr(13)
        SqlView = SqlView + "                            T.Codigo," + Chr(13)
        SqlView = SqlView + "                            L.Tipo" + Chr(13)
        SqlView = SqlView + "                   UNION" + Chr(13)
        SqlView = SqlView + "                   SELECT G.Registro AS Gems," + Chr(13)
        SqlView = SqlView + "                         '01' AS Codigo," + Chr(13)
        SqlView = SqlView + "                         'COMPRAS' AS Tipo," + Chr(13)
        SqlView = SqlView + "                          0 AS Total," + Chr(13)
        SqlView = SqlView + "                          SUM(I.Total + I.Ipi - I.ValorIcms - I.Pis - I.Cofins + I.SegFrete + I.DespAces + NVL(I.ValorStNaoDestacado,0)) AS EstGems" + Chr(13)
        SqlView = SqlView + "                   FROM EstGems G," + Chr(13)
        SqlView = SqlView + "                        EstGemsItem I" + Chr(13)
        SqlView = SqlView + "                   WHERE G.Registro = I.Registro" + Chr(13)
        SqlView = SqlView + "                   AND   G.Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "                   AND   G.Data  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "                   AND   G.TipoGems = '1'" + Chr(13)
        SqlView = SqlView + "                   AND   G.TipoMovimento IN" + Chr(13)
        SqlView = SqlView + "                                          (SELECT M.Codigo" + Chr(13)
        SqlView = SqlView + "                                           FROM CadTipoMovimento M" + Chr(13)
        SqlView = SqlView + "                                           WHERE M.EstoqueSaida = 'X'" + Chr(13)
        SqlView = SqlView + "                                           OR    M.EstoqueEntrada = 'X'" + Chr(13)
        SqlView = SqlView + "                                           OR    M.EstoqueSaidaDv = 'X'" + Chr(13)
        SqlView = SqlView + "                                           OR    M.EstoqueEntradaDv = 'X'" + Chr(13)
        SqlView = SqlView + "                                          )" + Chr(13)
        SqlView = SqlView + "                  GROUP BY G.Registro" + Chr(13)
        SqlView = SqlView + "                  ) A" + Chr(13)
        SqlView = SqlView + "             GROUP BY Gems," + Chr(13)
        SqlView = SqlView + "                      Codigo," + Chr(13)
        SqlView = SqlView + "                      Tipo" + Chr(13)
        SqlView = SqlView + "            ) B" + Chr(13)
        SqlView = SqlView + "       WHERE LivEstMovimento <> EstGems" + Chr(13)
        SqlView = SqlView + "       ) C" + Chr(13)
        SqlView = SqlView + " ORDER BY Gems," + Chr(13)
        SqlView = SqlView + "          Codigo" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Gems":               LstTam(AA) = 18:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Código":             LstTam(AA) = 6:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Tipo":               LstTam(AA) = 12:     LstPos(AA) = "Left":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "LivEstMovimento":    LstTam(AA) = 15:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "EstGems":            LstTam(AA) = 13:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Diferença":          LstTam(AA) = 13:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        LstItens = AA
End Sub
Private Sub Query006()
        SqlView = " SELECT SUM(Efetivar) AS Efetivar," + Chr(13)
        SqlView = SqlView + "        SUM(Efetivado) AS Efetivado" + Chr(13)
        SqlView = SqlView + " FROM (" + Chr(13)
        SqlView = SqlView + "       SELECT COUNT(*) AS Efetivar," + Chr(13)
        SqlView = SqlView + "              0 AS Efetivado" + Chr(13)
        SqlView = SqlView + "       FROM LivEstMovimentoFlag" + Chr(13)
        SqlView = SqlView + "       WHERE Empresa = '01'" + Chr(13)
        SqlView = SqlView + "       UNION" + Chr(13)
        SqlView = SqlView + "       SELECT 0 AS Efetivar ," + Chr(13)
        SqlView = SqlView + "              COUNT(*) AS Efetivado" + Chr(13)
        SqlView = SqlView + "       FROM (SELECT Produto" + Chr(13)
        SqlView = SqlView + "             FROM LivEstMovimento" + Chr(13)
        SqlView = SqlView + "             WHERE Empresa = '01'" + Chr(13)
        SqlView = SqlView + "             GROUP BY Produto" + Chr(13)
        SqlView = SqlView + "            ) A " + Chr(13)
        SqlView = SqlView + "       ) B" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "A Efetivar":         LstTam(AA) = 20:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999999#", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Efetivados":         LstTam(AA) = 20:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999999#", LstTam(AA))
        LstItens = AA
End Sub
Private Sub Query007()
        SqlView = " SELECT Empresa," + Chr(13)
        SqlView = SqlView + "        TO_CHAR(Data, 'MM/RRRR') AS MesAno," + Chr(13)
        SqlView = SqlView + "        COUNT(*) AS Registros" + Chr(13)
        SqlView = SqlView + " FROM EstGems" + Chr(13)
        SqlView = SqlView + " WHERE Data  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + " AND   EstoqueFiscalOk IS NULL" + Chr(13)
        SqlView = SqlView + " AND   ConferidoOk = 'X'" + Chr(13)
        SqlView = SqlView + " AND   TipoMovimento IN (SELECT Codigo" + Chr(13)
        SqlView = SqlView + "                         FROM CadTipoMovimento" + Chr(13)
        SqlView = SqlView + "                         WHERE EstoqueSaida = 'X'" + Chr(13)
        SqlView = SqlView + "                         OR    EstoqueEntrada = 'X'" + Chr(13)
        SqlView = SqlView + "                         OR    EstoqueSaidaDv = 'X'" + Chr(13)
        SqlView = SqlView + "                         OR    EstoqueEntradaDv = 'X'" + Chr(13)
        SqlView = SqlView + "                        )" + Chr(13)
        SqlView = SqlView + " AND   Registro IN (SELECT Registro FROM EstGemsItem)" + Chr(13)
        SqlView = SqlView + " GROUP BY Empresa," + Chr(13)
        SqlView = SqlView + "         TO_CHAR(Data, 'MM/RRRR')" + Chr(13)
        SqlView = SqlView + " ORDER BY Empresa," + Chr(13)
        SqlView = SqlView + "         TO_CHAR(Data, 'MM/RRRR')" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Empresa":            LstTam(AA) = 18:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "MesAno":             LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Registros":          LstTam(AA) = 13:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("99999999#", LstTam(AA))
        LstItens = AA
End Sub
Private Sub Query008()
        SqlView = "  SELECT" + Chr(13)
        SqlView = SqlView + " G.Data," + Chr(13)
        SqlView = SqlView + " G.TipoGems AS Tipo, " + Chr(13)
        SqlView = SqlView + " G.Registro," + Chr(13)
        SqlView = SqlView + " G.TipoMovimento AS TMov, " + Chr(13)
        SqlView = SqlView + " G.Cfop, " + Chr(13)
        SqlView = SqlView + " G.DocumentoEspecie AS Especie, " + Chr(13)
        SqlView = SqlView + " G.Documento, " + Chr(13)
        SqlView = SqlView + " G.DocumentoEmitente AS Fornecedor," + Chr(13)
        SqlView = SqlView + " F.Nome," + Chr(13)
        SqlView = SqlView + " G.ValorContabil" + Chr(13)
        SqlView = SqlView + " FROM EstGems G,CadFornecedor F" + Chr(13)
        SqlView = SqlView + " WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
        SqlView = SqlView + " AND   G.Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + " AND   G.Data  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + " AND   G.EstoqueFiscalOk IS NULL" + Chr(13)
        SqlView = SqlView + " AND   G.TipoMovimento IN (SELECT Codigo" + Chr(13)
        SqlView = SqlView + "                           FROM  CadTipoMovimento C" + Chr(13)
        SqlView = SqlView + "                           WHERE C.EstoqueSaida = 'X'" + Chr(13)
        SqlView = SqlView + "                           OR    C.EstoqueEntrada = 'X'" + Chr(13)
        SqlView = SqlView + "                           OR    C.EstoqueSaidaDv = 'X'" + Chr(13)
        SqlView = SqlView + "                           OR    C.EstoqueEntradaDv = 'X')" + Chr(13)
        SqlView = SqlView + "  AND G.Registro IN (SELECT Registro FROM EstGemsItem)" + Chr(13)
        SqlView = SqlView + "  ORDER BY G.Data,G.TipoGems,G.Registro" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Data":            LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Tipo":            LstTam(AA) = 4:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Registro":        LstTam(AA) = 8:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "TipoMov":         LstTam(AA) = 7:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Cfop":            LstTam(AA) = 4:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Especie":         LstTam(AA) = 7:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Documento":       LstTam(AA) = 9:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Fornecedor":      LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Nome":            LstTam(AA) = 30:     LstPos(AA) = "Left":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Valor Contabil":  LstTam(AA) = 15:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        LstItens = AA
End Sub
Private Sub Query009()
        SqlView = "  SELECT" + Chr(13)
        SqlView = SqlView + " G.Data," + Chr(13)
        SqlView = SqlView + " G.TipoGems AS Tipo," + Chr(13)
        SqlView = SqlView + " G.Registro," + Chr(13)
        SqlView = SqlView + " G.TipoMovimento AS TipoMov," + Chr(13)
        SqlView = SqlView + " T.Nome," + Chr(13)
        SqlView = SqlView + " G.Cfop," + Chr(13)
        SqlView = SqlView + " G.DocumentoEspecie AS Especie," + Chr(13)
        SqlView = SqlView + " G.Documento," + Chr(13)
        SqlView = SqlView + " G.DocumentoEmitente AS Fornecedor," + Chr(13)
        SqlView = SqlView + " G.DocumentoCnpjCpf AS CnpjCpf," + Chr(13)
        SqlView = SqlView + " G.SituacaoDocFiscal AS Situacao," + Chr(13)
        SqlView = SqlView + " T.EstoqueSaida AS Saida," + Chr(13)
        SqlView = SqlView + " T.EstoqueEntrada AS Entrada," + Chr(13)
        SqlView = SqlView + " T.EstoqueSaidaDv AS Sai_Dv," + Chr(13)
        SqlView = SqlView + " T.EstoqueEntradaDv AS Ent_Dv," + Chr(13)
        SqlView = SqlView + " G.Observacao" + Chr(13)
        SqlView = SqlView + " FROM  EstGems G, CadTipoMovimento T" + Chr(13)
        SqlView = SqlView + " WHERE G.TipoMovimento = T.Codigo" + Chr(13)
        SqlView = SqlView + " AND   G.Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + " AND   G.Data  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + " AND   G.Registro NOT IN (SELECT Gems" + Chr(13)
        SqlView = SqlView + "                          FROM LivEstMovimento" + Chr(13)
        SqlView = SqlView + "                          WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "                          AND   Data  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "                         )" + Chr(13)
        SqlView = SqlView + "  ORDER BY G.Data,G.TipoGems,G.Registro" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Data":            LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Tipo":            LstTam(AA) = 4:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Registro":        LstTam(AA) = 8:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "TipoMov":         LstTam(AA) = 7:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Nome":            LstTam(AA) = 20:     LstPos(AA) = "Left":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Cfop":            LstTam(AA) = 4:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Especie":         LstTam(AA) = 7:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Documento":       LstTam(AA) = 9:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Fornecedor":      LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "CnpjCpf":         LstTam(AA) = 18:     LstPos(AA) = "Left":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Situação":        LstTam(AA) = 8:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Saida":           LstTam(AA) = 5:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Entrada":         LstTam(AA) = 7:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Sai_Dv":          LstTam(AA) = 6:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Ent_Dv":          LstTam(AA) = 6:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        LstItens = AA
End Sub
Private Sub Query010()
        SqlView = " SELECT V.Gems,V.Produto,P.Nome" + Chr(13)
        SqlView = SqlView + " FROM (SELECT Gems, Produto" + Chr(13)
        SqlView = SqlView + "       FROM LivEstMovimento" + Chr(13)
        SqlView = SqlView + "       WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
        SqlView = SqlView + "       AND   Data  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "       MINUS" + Chr(13)
        SqlView = SqlView + "       SELECT Registro AS Gems, Produto" + Chr(13)
        SqlView = SqlView + "       FROM EstGemsItem" + Chr(13)
        SqlView = SqlView + "      ) V," + Chr(13)
        SqlView = SqlView + "      CadProduto P" + Chr(13)
        SqlView = SqlView + " WHERE V.Produto = P.Codigo" + Chr(13)
        SqlView = SqlView + " ORDER BY Gems, Produto" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Gems":            LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Produto":         LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Nome":            LstTam(AA) = 40:     LstPos(AA) = "Left":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        LstItens = AA
End Sub
Private Sub Query011()
        SqlView = " SELECT * FROM(" + Chr(13)
        SqlView = SqlView + "               SELECT 'FAT' AS Tipo," + Chr(13)
        SqlView = SqlView + "               O.Codigo," + Chr(13)
        SqlView = SqlView + "               O.Nome AS Op_Superus," + Chr(13)
        SqlView = SqlView + "               T.Codigo AS CodIntegracao," + Chr(13)
        SqlView = SqlView + "               T.Nome Op_LINNER," + Chr(13)
        SqlView = SqlView + "               O.Mip," + Chr(13)
        SqlView = SqlView + "               T.EstoqueSaida," + Chr(13)
        SqlView = SqlView + "               T.EstoqueEntrada," + Chr(13)
        SqlView = SqlView + "               T.EstoqueSaidaDv ," + Chr(13)
        SqlView = SqlView + "               T.EstoqueEntradaDv" + Chr(13)
        SqlView = SqlView + "               FROM " + CaminhoSistemaTerceiros + ".Operacoes O," + Chr(13)
        SqlView = SqlView + "               CadTipoMovimento T" + Chr(13)
        SqlView = SqlView + "               WHERE TO_NUMBER(T.Codigo) = O.CodigoIntegracao" + Chr(13)
        SqlView = SqlView + "               UNION" + Chr(13)
        SqlView = SqlView + "               SELECT 'ENT' AS Tipo," + Chr(13)
        SqlView = SqlView + "               O.Codigo," + Chr(13)
        SqlView = SqlView + "               O.Nome AS Op_Superus," + Chr(13)
        SqlView = SqlView + "               T.Codigo AS CodIntegracao," + Chr(13)
        SqlView = SqlView + "               T.Nome Op_LINNER," + Chr(13)
        SqlView = SqlView + "               NULL AS Mip," + Chr(13)
        SqlView = SqlView + "               T.EstoqueSaida," + Chr(13)
        SqlView = SqlView + "               T.EstoqueEntrada," + Chr(13)
        SqlView = SqlView + "               T.EstoqueSaidaDv," + Chr(13)
        SqlView = SqlView + "               T.EstoqueEntradaDv" + Chr(13)
        SqlView = SqlView + "               FROM " + CaminhoSistemaTerceiros + ".Operacoes_Entradas O," + Chr(13)
        SqlView = SqlView + "               CadTipoMovimento T" + Chr(13)
        SqlView = SqlView + "               WHERE TO_NUMBER(T.Codigo) = O.CodigoIntegracao" + Chr(13)
        SqlView = SqlView + "              ) A" + Chr(13)
        SqlView = SqlView + " ORDER BY Tipo, Codigo" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Tipo":            LstTam(AA) = 4:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Codigo":          LstTam(AA) = 6:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Op_Superus":      LstTam(AA) = 30:     LstPos(AA) = "Left":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Integracao":      LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Op_Linner":       LstTam(AA) = 30:     LstPos(AA) = "Left":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Mip":             LstTam(AA) = 3:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Saída":           LstTam(AA) = 5:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Entrada":         LstTam(AA) = 7:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Saida Dv":        LstTam(AA) = 8:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Entrada Dv":      LstTam(AA) = 10:     LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        LstItens = AA
End Sub
Private Sub Query012()
        SqlView = " SELECT  S.Empresa                                               AS Empresa," + Chr(13)
        SqlView = SqlView + "        S.Cfop                                                  AS Cfop," + Chr(13)
        SqlView = SqlView + "        S.Tm_Linner                                             AS TM_Linner," + Chr(13)
        SqlView = SqlView + "        NVL(S.Base_Icms_View,0)                                 AS Base_Icms_View," + Chr(13)
        SqlView = SqlView + "        NVL(L.Base_Icms_Linner,0)                               AS Base_Icms_Linner," + Chr(13)
        SqlView = SqlView + "        NVL(S.Base_Icms_View,0) - NVL(L.Base_Icms_Linner,0)     AS Dif_Base_Icms," + Chr(13)
        SqlView = SqlView + "        NVL(S.Base_ISenta_View,0)                               AS Base_ISenta_View," + Chr(13)
        SqlView = SqlView + "        NVL(L.Base_ISenta_Linner,0)                             AS Base_ISenta_Linner," + Chr(13)
        SqlView = SqlView + "        NVL(S.Base_ISenta_View,0) - NVL(L.Base_ISenta_Linner,0) AS Dif_Base_ISenta," + Chr(13)
        SqlView = SqlView + "        NVL(S.Base_Outras_View,0)                               AS Base_Outras_View," + Chr(13)
        SqlView = SqlView + "        NVL(L.Base_Outras_Linner,0)                             AS Base_Outras_Linner," + Chr(13)
        SqlView = SqlView + "        NVL(S.Base_Outras_View,0) - NVL(L.Base_Outras_Linner,0) AS Dif_Base_Outras," + Chr(13)
        SqlView = SqlView + "        NVL(S.Valor_Icms_View,0)                                AS Valor_Icms_View," + Chr(13)
        SqlView = SqlView + "        NVL(L.Valor_Icms_Linner,0)                              AS Valor_Icms_Linner," + Chr(13)
        SqlView = SqlView + "        NVL(S.Valor_Icms_View,0) - NVL(L.Valor_Icms_Linner,0)   AS Dif_Valor_Icms" + Chr(13)
        SqlView = SqlView + " FROM (SELECT Lj.NumeroLoja                AS Empresa," + Chr(13)
        SqlView = SqlView + "              Vf.Cfop                      AS Cfop," + Chr(13)
        SqlView = SqlView + "              Vf.TipoMovimentacao          AS  Tm_Linner," + Chr(13)
        SqlView = SqlView + "              SUM(NVL(Vf.IcmsBase,0))      AS  Base_Icms_View," + Chr(13)
        SqlView = SqlView + "              SUM(NVL(Vf.IcmsIsento,0))    AS  Base_ISenta_View," + Chr(13)
        SqlView = SqlView + "              SUM(NVL(Vf.IcmsOutras,0))    AS  Base_Outras_View," + Chr(13)
        SqlView = SqlView + "              SUM(NVL(Vf.IcmsImposto,0))   AS  Valor_Icms_View" + Chr(13)
        SqlView = SqlView + "       FROM   " + CaminhoSistemaTerceiros + ".VI_SL_VendaSpedIdo_Fiscais   Vf," + Chr(13)
        SqlView = SqlView + "              " + CaminhoSistemaTerceiros + ".Loja                         Lj" + Chr(13)
        SqlView = SqlView + "       WHERE Vf.Loja = Lj.Codigo" + Chr(13)
        SqlView = SqlView + "       AND   Vf.Emissao  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "       GROUP BY Vf.Cfop," + Chr(13)
        SqlView = SqlView + "                Lj.NumeroLoja," + Chr(13)
        SqlView = SqlView + "                Vf.TipoMovimentacao" + Chr(13)
        SqlView = SqlView + "     ) S," + Chr(13)
        SqlView = SqlView + "      (SELECT Eg.Empresa                 AS Empresa," + Chr(13)
        SqlView = SqlView + "              Ef.Cfop                    AS Cfop," + Chr(13)
        SqlView = SqlView + "              Ef.TipoMovimento           AS Tm_Linner," + Chr(13)
        SqlView = SqlView + "              SUM(NVL(Ef.IcmsBase,0))    AS Base_Icms_Linner," + Chr(13)
        SqlView = SqlView + "              SUM(NVL(Ef.IcmsIsento,0))  AS Base_ISenta_Linner," + Chr(13)
        SqlView = SqlView + "              SUM(NVL(Ef.IcmsOutras,0))  AS Base_Outras_Linner," + Chr(13)
        SqlView = SqlView + "              SUM(NVL(Ef.IcmsImposto,0)) AS Valor_Icms_Linner" + Chr(13)
        SqlView = SqlView + "       FROM  VendaPedidoFiscais   Ef," + Chr(13)
        SqlView = SqlView + "             VendaPedido          Eg" + Chr(13)
        SqlView = SqlView + "       WHERE Ef.Registro = Eg.Registro" + Chr(13)
        SqlView = SqlView + "       AND   Eg.DataPedido  " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SqlView = SqlView + "       GROUP BY Eg.Empresa," + Chr(13)
        SqlView = SqlView + "               Ef.Cfop," + Chr(13)
        SqlView = SqlView + "               Ef.TipoMovimento" + Chr(13)
        SqlView = SqlView + "      ) L" + Chr(13)
        SqlView = SqlView + " WHERE S.Cfop      = L.Cfop                      " + Chr(13)
        SqlView = SqlView + " AND   S.Empresa   = TO_NUMBER(L.Empresa)        " + Chr(13)
        SqlView = SqlView + " AND   S.Tm_Linner = TO_NUMBER(L.Tm_Linner)      " + Chr(13)
        SqlView = SqlView + " AND   S.Empresa = To_Number(" + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + ")" + Chr(13)
        SqlView = SqlView + " ORDER BY S.Empresa," + Chr(13)
        SqlView = SqlView + "          S.Cfop," + Chr(13)
        SqlView = SqlView + "          S.Tm_Linner" + Chr(13)
        '*******************************************************************************************************************
        AA = 0
        AA = AA + 1: LstNom(AA) = "Empresa":            LstTam(AA) = 7:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Cfop":               LstTam(AA) = 4:      LstPos(AA) = "Center":      LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "TM_Linner":          LstTam(AA) = 9:     LstPos(AA) = "Left":        LstMas(AA) = "\" + Space(LstTam(AA) - 2) + "\"
        AA = AA + 1: LstNom(AA) = "Base_Icms_View":     LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Base_Icms_Linner":   LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Dif_Base_Icms":      LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Base_Isenta_View":   LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Base_Isenta_Linner": LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Dif_Base_Isenta":    LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Base_Outras_View":   LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Base_Outras_Linner": LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Dif_Base_Outras":    LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Valor_Icms_View":    LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Valor_Icms_Linner":  LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        AA = AA + 1: LstNom(AA) = "Dif_Valor_Icms":     LstTam(AA) = 18:     LstPos(AA) = "Right":       LstMas(AA) = MRightSt("999.999.99#,##", LstTam(AA))
        LstItens = AA
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        If Right(TxtDataIni, 7) <> Right(TxtDataFin, 7) Then
           TxtDataIni.SetFocus
        End If
    End If
End Sub
Private Sub TxtProd_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
