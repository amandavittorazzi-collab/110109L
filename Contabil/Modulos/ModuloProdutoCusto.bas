Attribute VB_Name = "ModuloProdutoCusto"
Public Function VerificarPraticado(ByVal Empresa As String, ByVal Produto As String) As Double
    Dim Praticado As Double
    SqlTmp = " SELECT Praticado FROM CadProdutoPraticado WHERE Empresa = " + MSqlStr(Empresa) + " AND   Codigo = " + MSqlStr(Produto)
    Set TblConsPraticado = AbreTabela.SqlSELECT(SqlTmp)
    Praticado = 0
    If Not (TblConsPraticado.EOF) Then
       Praticado = TblConsPraticado("Praticado")
    End If
    Set TblConsPraticado = Nothing
    VerificarPraticado = Praticado
End Function
Public Function ProdutoFormacao()
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    For A = 1 To 99
      CustoOper(A) = 0
    Next A
    SqlTmp = " SELECT * FROM CadProdutoCOperacional "
    Set TblConsCalcCus = AbreTabela.SqlSELECT(SqlTmp)
    If Not (TblConsCalcCus.EOF) Then
       TblConsCalcCus.MoveFirst
       While Not (TblConsCalcCus.EOF)
            CustoOper(TblConsCalcCus("Empresa")) = TblConsCalcCus("Percentual")
            TblConsCalcCus.MoveNext
       Wend
    End If
    Set TblConsCalcCus = Nothing
    '****************************************************************************************************************************
    SqlTmp = " SELECT * FROM " + CaminhoOracle + ".CadProdutoFormacao "
    Set TblConsCalcCus = AbreTabela.SqlSELECT(SqlTmp)
    If Not (TblConsCalcCus.EOF) Then
        EmpresaMestre = MNull(TblConsCalcCus("EmpresaMestre"))
        LogRed = MNull(TblConsCalcCus("LogRed"))
        LogCus = MNull(TblConsCalcCus("LogCus"))
        LogMar = MNull(TblConsCalcCus("LogMar"))
        LogArr = MNull(TblConsCalcCus("LogArr"))
        MargemBurra = False: If LogMar = "X" Then MargemBurra = True
        LogPauta = MNull(TblConsCalcCus("Pauta"))
        Set TblConsCalcCus = Nothing
        Exit Function
    Else
        EmpresaMestre = ""
        LogRed = ""
        LogCus = ""
        LogMar = ""
        LogArr = ""
        LogPauta = ""
        EmpresaMestre = UCase(InputBox("Empresa Mestre (EE)", "ATENÇÃO ! ! !", "01", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
        Msg = MsgBox("Diferença de Icms será a Padrão ???", vbExclamation + vbYesNo, "Configuração do CadProdutoFormacao")
        If Msg = vbYes Then LogRed = "X"
        Msg = MsgBox("Preço de Venda Sobre Custo Final ???", vbExclamation + vbYesNo, "Configuração do CadProdutoFormacao")
        If Msg = vbYes Then LogCus = "X"
        Msg = MsgBox("Margem Burra para Preço de Venda ???", vbExclamation + vbYesNo, "Configuração do CadProdutoFormacao")
        If Msg = vbYes Then LogMar = "X"
        Msg = MsgBox("Arredondamento Padrao no Preço de Venda ???", vbExclamation + vbYesNo + vbDefaultButton2, "Configuração do CadProdutoFormacao")
        If Msg = vbYes Then LogArr = "X"
        Msg = MsgBox("Industria com Pauta Fiscal ???", vbExclamation + vbYesNo + vbDefaultButton2, "Configuração do CadProdutoFormacao")
        If Msg = vbYes Then LogPauta = "X"
        '****************************************************************************************************************************
        SqlTmp = " INSERT INTO " + CaminhoOracle + ".CadProdutoFormacao  (EmpresaMestre,LogRed,LogCus,LogMar,LogArr,Pauta)" + Chr(13)
        SqlTmp = SqlTmp + " VALUES ("
        SqlTmp = SqlTmp + AspTip + MNull(EmpresaMestre) + AspTip + ","
        SqlTmp = SqlTmp + AspTip + MNull(LogRed) + AspTip + ","
        SqlTmp = SqlTmp + AspTip + MNull(LogCus) + AspTip + ","
        SqlTmp = SqlTmp + AspTip + MNull(LogMar) + AspTip + ","
        SqlTmp = SqlTmp + AspTip + MNull(LogArr) + AspTip + ","
        SqlTmp = SqlTmp + AspTip + MNull(LogPauta) + AspTip + ")"
        AbreTabela.SqlSELECT (SqlTmp)
        '****************************************************************************************************************************
        ProdutoFormacao
    End If
End Function
Public Sub CalculaCustoProduto( _
     CustoEmpresa As String, _
     CustoBaseVlr As Double, _
     ReposicaoVlr As Double, VlrReposicaoCx As Double, _
     FretePer As Single, VlrFrete As Double, _
     IpiPer As Single, VlrIpi As Double, _
     PisPer As Single, CofinsPer As Single, _
     IcmsPer As Single, IcmsVendaPer As Single, VlrIcms As Double, _
     DescontoPer As Single, VlrDesconto As Double, _
     DescontoNFPer As Single, DescontoMercadoriaPer As Single, _
     ConversorFatorQtd As Single, CompraFatorQtd As Single, _
     VlrCustoFinal As Double, _
     VlrCustoIcms As Double, _
     VlrCustoVista As Double, _
     VlrCustoPrazo As Double, _
     VlrCustoDevolucao As Double, _
     VlrCustoTransferencia As Double, _
     MargemPer As Single, VlrVenda As Double, _
     AnalisaMargem As Boolean)
    '****************************************************************************************************************************
    Dim SqlTmp As String
    '****************************************************************************************************************************
    If MVal(ConversorFatorQtd) = 0 Or MVal(CompraFatorQtd) = 0 Then
        MsgBox "Atenção - Verifique Conversores Zerados", vbCritical, "Atenção !!!"
        Exit Sub
    End If
    If TipoOracle = "VAREJO" Then
        If MVal(MargemPer) = 0 And AnalisaMargem = True Then
            MsgBox "Atenção - Verifique Margem Zerada", vbCritical, "Atenção !!!"
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    CustoBaseVlr = MVal(CustoBaseVlr)
    ReposicaoVlr = MVal(ReposicaoVlr)
    FretePer = MVal(FretePer)
    IpiPer = MVal(IpiPer)
    IcmsPer = MVal(IcmsPer)
    IcmsVendaPer = MVal(IcmsVendaPer)
    DescontoPer = MVal(DescontoPer)
    DescontoNFPer = MVal(DescontoNFPer)
    DescontoMercadoriaPer = MVal(DescontoMercadoriaPer)
    MargemPer = MVal(MargemPer)
    ConversorFatorQtd = MVal(ConversorFatorQtd)
    CompraFatorQtd = MVal(CompraFatorQtd)
    '****************************************************************************************************************************
    Dim VlrReposicao As Double
    '****************************************************************************************************************************
    Dim PerFrete As Single
    '****************************************************************************************************************************
    Dim PerIpi As Single
    Dim VlrComIpi As Double
    Dim VlrSemIpi As Double
    '****************************************************************************************************************************
    Dim PerIcm As Single
    '****************************************************************************************************************************
    Dim PerDesconto As Single
    Dim PerDescontoNF As Single
    Dim PerDescontoMercadoria As Single
    '****************************************************************************************************************************
    Dim PerMargem As Single
    '****************************************************************************************************************************
    CustoBase = 1 - CustoBaseVlr / 100
    '************************************************************************************************************************
    '***************************************** REPOSICAO ********************************************************************
    '************************************************************************************************************************
    VlrReposicao = ReposicaoVlr
    '************************************************************************************************************************
    '***************************************** FRETE ************************************************************************
    '************************************************************************************************************************
    PerFrete = FretePer
    '************************************************************************************************************************
    '***************************************** IPI **************************************************************************
    '************************************************************************************************************************
    PerIpi = IpiPer * CustoBase
    VlrIpi = VlrReposicao * PerIpi / 100
    '************************************************************************************************************************
    '***************************************** FRETE ************************************************************************
    '************************************************************************************************************************
    PerFrete = FretePer
    VlrFrete = (VlrReposicao + VlrIpi) * PerFrete / 100
    '************************************************************************************************************************
    '***************************************** ImpostoS *********************************************************************
    '************************************************************************************************************************
    If LogRed <> "" Then
        VlrIcms = VlrReposicao * IcmsPer / 100
        CustoMercadoria = (VlrReposicao + VlrFrete)
        CustoIpiMercadoria = VlrIpi
        CustoMercadoriaFinal = CustoMercadoria + CustoIpiMercadoria
    Else
        PerIcm = IcmsPer * CustoBase
        PerImposto = (PisPer + CofinsPer + IcmsVendaPer)
        
        
        VlrDescontoMercadoriaIcms = VlrReposicao - (VlrReposicao / (1 + (DescontoMercadoriaPer / 100)))
        VlrDescontoNFIcms = VlrReposicao * DescontoNFPer / 100
        
        CustoMercadoria = (VlrReposicao + VlrFrete) * (1 + (PerIcm / (100 - PerImposto)))
        VlrIcms = (VlrReposicao - (VlrDescontoMercadoriaIcms + VlrDescontoNFIcms) + VlrFrete) * ((PerIcm / (100 - PerImposto)))
        
        CustoIpiMercadoria = VlrIpi * (1 + (PerImposto) / (100 - PerImposto))
        CustoMercadoriaFinal = CustoMercadoria + CustoIpiMercadoria
        
    End If
    '************************************************************************************************************************
    '***************************************** DESCONTO *********************************************************************
    '************************************************************************************************************************
    PerDesconto = DescontoPer
    VlrDesconto = CustoMercadoriaFinal * PerDesconto / 100
    '************************************************************************************************************************
    '***************************************** DESCONTOMERCADORIA ***********************************************************
    '************************************************************************************************************************
    If DescontoMercadoriaPer <> 0 Then
        PerDescontoMercadoria = DescontoMercadoriaPer
        VlrDescontoMercadoria = CustoMercadoriaFinal - (CustoMercadoriaFinal / (1 + (PerDescontoMercadoria / 100)))
    Else
        PerDescontoMercadoria = 0
        VlrDescontoMercadoria = 0
    End If
    '************************************************************************************************************************
    '***************************************** DESCONTONF *******************************************************************
    '************************************************************************************************************************
    PerDescontoNF = DescontoNFPer
    If PerDescontoNF <> 0 Then
        VlrDescontoNF = CustoMercadoriaFinal * PerDescontoNF / 100
        VlrDescontoNF = VlrDescontoNF - (VlrDescontoMercadoria * PerDescontoNF / 100)
    Else
        VlrDescontoNF = 0
    End If
    '************************************************************************************************************************
    '***************************************** CUSTOFINAL *******************************************************************
    '************************************************************************************************************************
    VlrCustoFinal = VlrReposicao + VlrIpi + VlrFrete + VlrIcms - VlrDescontoNF - VlrDescontoMercadoria
    VlrCustoFinal = VlrCustoFinal + VlrCustoFinal * CustoOper(MVal(CustoEmpresa)) / 100
    '************************************************************************************************************************
    '***************************************** CUSTOICMS ********************************************************************
    '************************************************************************************************************************
    If LogRed <> "" Then
        VlrCustoIcms = VlrCustoFinal - VlrIcms
    Else
        VlrCustoIcms = VlrCustoFinal * (1 - IcmsPer / 100)
    End If
    '************************************************************************************************************************
    '***************************************** CUSTOPrazo *******************************************************************
    '************************************************************************************************************************
    VlrCustoPrazo = VlrCustoFinal
    '************************************************************************************************************************
    '***************************************** CUSTOVISTA *******************************************************************
    '************************************************************************************************************************
    VlrCustoVista = VlrCustoFinal - VlrDesconto
    '************************************************************************************************************************
    '***************************************** VENDA ************************************************************************
    '************************************************************************************************************************
    PerMargem = MargemPer
    If LogCus <> "" Then
       VlrCalcVenda = VlrCustoFinal
    Else
       VlrCalcVenda = VlrReposicao + VlrFrete
    End If
    If LogMar <> "" Then
        VlrVenda = Fix(((VlrCalcVenda) * (1 + (PerMargem / 100))) * 100 + 0.5) / 100
    Else
        If (1 - (PerMargem / 100)) <> 0 Then
            VlrVenda = Fix(((VlrCalcVenda) / (1 - (PerMargem / 100))) * 100 + 0.5) / 100
        End If
    End If
    VlrVendaReal = VlrVenda
    '************************************************************************************************************************
    '***************************************** ARREDONDAMENTO ***************************************************************
    '************************************************************************************************************************
    VlrVenda = PrecoArredondado(VlrVenda)
    '****************************************************************************************************************************
    '********************************************* REPOSICAOCX ******************************************************************
    '****************************************************************************************************************************
    VlrReposicaoCx = VlrReposicao * CompraFatorQtd / ConversorFatorQtd
    VlrReposicaoCx = Fix(VlrReposicaoCx * 10000 + 0.5) / 10000
    '****************************************************************************************************************************
    '********************************************* CUSTODEVOLUCAO ***************************************************************
    '****************************************************************************************************************************
    VlrCustoDevolucao = VlrReposicao + VlrIpi
    VlrCustoDevolucao = VlrCustoDevolucao - (VlrCustoDevolucao - (VlrCustoDevolucao / (1 + PerDescontoMercadoria / 100)))
    VlrCustoDevolucao = VlrCustoDevolucao - (VlrCustoDevolucao * (PerDescontoNF) / 100)
    VlrCustoDevolucao = Fix(VlrCustoDevolucao * 10000 + 0.5) / 10000
    '****************************************************************************************************************************
    '********************************************* CUSTOTRANSFERENCIA ***********************************************************
    '****************************************************************************************************************************
    VlrCustoTransferencia = VlrReposicao + VlrIpi
    VlrCustoTransferencia = VlrCustoTransferencia + VlrFrete
    VlrCustoTransferencia = VlrCustoTransferencia - (VlrCustoTransferencia - (VlrCustoTransferencia / (1 + PerDescontoMercadoria / 100)))
    VlrCustoTransferencia = VlrCustoTransferencia - (VlrCustoTransferencia * (PerDescontoNF) / 100)
    VlrCustoTransferencia = Fix(VlrCustoTransferencia * 10000 + 0.5) / 10000
    '****************************************************************************************************************************
    BaseReposicao = VlrReposicao - VlrDescontoMercadoria - VlrDescontoNF
    ImpostoCompra = (BaseReposicao * (IcmsVendaPer - IcmsPer) / 100) + (VlrFrete * 12 / 100) + (BaseReposicao + VlrFrete) * (PisPer + CofinsPer) / 100
    ImpostoVenda = VlrVenda * (IcmsVendaPer + PisPer + CofinsPer) / 100
    '****************************************************************************************************************************
    If FrmCadProdutoDemonstrativo.Visible = True Then
        FrmCadProdutoDemonstrativo.ListaDemontrativo.Clear
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Valor Reposição        " + MFormat(VlrReposicao, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Frete          " + MFormat(PerFrete, "99#,##% ") + MFormat(VlrFrete, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Ipi            " + MFormat(PerIpi, "99#,##% ") + MFormat(VlrIpi, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Diferença de Impostos  " + MFormat(VlrIcms, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Valor Base Reposição   " + MFormat(BaseReposicao, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Dif de Icms    " + MFormat((IcmsPer), "99#,##% ") + MFormat(BaseReposicao * (IcmsPer) / 100 + 0.00004, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Icms Credito   " + MFormat((IcmsVendaPer - IcmsPer), "99#,##% ") + MFormat(BaseReposicao * (IcmsVendaPer - IcmsPer) / 100 + 0.00004, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Icms S/Frete   " + MFormat(12, "99#,##% ") + MFormat(VlrFrete * 12 / 100, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Pis Credito    " + MFormat(PisPer, "99#,##% ") + MFormat((BaseReposicao + VlrFrete) * PisPer / 100 + 0.00004, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Cofins Credito " + MFormat(CofinsPer, "99#,##% ") + MFormat((BaseReposicao + VlrFrete) * CofinsPer / 100 + 0.00004, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Impostos S/Compra      " + MFormat(ImpostoCompra, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem (String(80, "-"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Custo Reposição        " + MFormat(VlrReposicao - ImpostoCompra, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem (String(80, "-"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Desc.Financeiro" + MFormat(PerDesconto, "99#,##% ") + MFormat(VlrDesconto, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Desc.Mercadoria" + MFormat(PerDescontoMercadoria, "99#,##% ") + MFormat(VlrDescontoMercadoria, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Desc.N.Fiscal  " + MFormat(PerDescontoNF, "99#,##% ") + MFormat(VlrDescontoNF, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem (String(80, "-"))
        CustoRepEfet = (VlrReposicao - ImpostoCompra) - (VlrDesconto + VlrDescontoMercadoria + VlrDescontoNF) + (VlrFrete + VlrIpi) + (VlrFrete * 12 / 100)
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Custo Repos.Efetivo    " + MFormat(CustoRepEfet, "99999#,####"))
        VendaSugEft = CustoRepEfet / (1 - (PerMargem / 100)) / (1 - ((IcmsVendaPer + PisPer + CofinsPer)) / 100)
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Venda S/Custo Rep.Efet." + MFormat(VendaSugEft, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Margem e Venda " + MFormat(PerMargem, "99#,##% ") + MFormat(VlrVendaReal, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Venda c/Arredondamento " + MFormat(VlrVenda, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem (String(80, "-"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Icms Debito    " + MFormat(IcmsVendaPer, "99#,##% ") + MFormat(VlrVenda * IcmsVendaPer / 100 + 0.00004, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Pis Debito     " + MFormat(PisPer, "99#,##% ") + MFormat(VlrVenda * PisPer / 100 + 0.00004, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Cofins Debito  " + MFormat(CofinsPer, "99#,##% ") + MFormat(VlrVenda * CofinsPer / 100 + 0.00004, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Impostos S/Venda       " + MFormat(ImpostoVenda, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem (String(80, "-"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Arrecadação S/Venda    " + MFormat(VlrVenda - ImpostoVenda, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem (String(80, "-"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Custo Reposição        " + MFormat(VlrReposicao - ImpostoCompra, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Custo Mercadoria S/IPI " + MFormat(CustoMercadoria, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Custo Ipi Mercadoria   " + MFormat(CustoIpiMercadoria, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Custo Mercadoria Final " + MFormat(VlrCustoTransferencia, "99999#,####"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem (String(80, "#"))
        LBruto = (VlrVenda - ImpostoVenda) - (VlrCustoTransferencia)
        If VlrVenda <> 0 Then
            LBrutoPer = LBruto / VlrVenda * 100
        Else
            LBrutoPer = 0
        End If
        FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem ("Lucro Bruto  " + MFormat(LBrutoPer, "99#,####% ") + MFormat(LBruto, "99999#,####"))
       'FrmCadProdutoDemonstrativo.ListaDemontrativo.AddItem (String(80, "#"))
        FrmCadProdutoDemonstrativo.ListaDemontrativo.TopIndex = FrmCadProdutoDemonstrativo.ListaDemontrativo.ListCount - 1
    End If
End Sub

Public Function VerificarPrecoVenda(ByVal Codigo As String, ByVal Empresa As String, ByVal DataBase As String, Optional Promocao As Boolean = True) As Double
    '****************************************************************************************************************************
    Dim SqlTmp As String
    '****************************************************************************************************************************
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        If Empresa > "50" Then
            Empresa = PFormat(Empresa - 50, "##")
        Else
            Empresa = PFormat(Empresa, "##")
        End If
    End If
    '****************************************************************************************************************************
    SqlTmp = " SELECT /*+ RULE */ Promocao FROM (" + Chr(13)
    SqlTmp = SqlTmp + "      SELECT * FROM (" + Chr(13)
    SqlTmp = SqlTmp + "                     SELECT * FROM (" + Chr(13)
    SqlTmp = SqlTmp + "                                    SELECT * FROM (" + Chr(13)
    SqlTmp = SqlTmp + "                                                   SELECT PromocaoInicio AS DataBase,PromocaoFinal,Promocao" + Chr(13)
    SqlTmp = SqlTmp + "                                                   FROM  CadProdutoPromocao" + Chr(13)
    SqlTmp = SqlTmp + "                                                   WHERE Codigo = " + MSqlStr(Codigo) + Chr(13)
    SqlTmp = SqlTmp + "                                                   AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
    SqlTmp = SqlTmp + "                                                   AND   (" + Chr(13)
    SqlTmp = SqlTmp + "                                                            (" + Chr(13)
    SqlTmp = SqlTmp + "                                                             " + MSqlDat(DataBase) + " >= PromocaoInicio" + Chr(13)
    SqlTmp = SqlTmp + "                                                             AND " + Chr(13)
    SqlTmp = SqlTmp + "                                                             " + MSqlDat(DataBase) + " <= PromocaoFinal" + Chr(13)
    SqlTmp = SqlTmp + "                                                            )" + Chr(13)
    SqlTmp = SqlTmp + "                                                         )" + Chr(13)
    SqlTmp = SqlTmp + "                                                   ORDER BY PromocaoFinal ,PromocaoInicio DESC" + Chr(13)
    SqlTmp = SqlTmp + "                                                   )" + Chr(13)
    SqlTmp = SqlTmp + "                                    UNION ALL" + Chr(13)
    SqlTmp = SqlTmp + "                                    SELECT * FROM (" + Chr(13)
    SqlTmp = SqlTmp + "                                                   SELECT PromocaoFinal AS DataBase,PromocaoFinal,Promocao" + Chr(13)
    SqlTmp = SqlTmp + "                                                   FROM  CadProdutoPromocao" + Chr(13)
    SqlTmp = SqlTmp + "                                                   WHERE Codigo = " + MSqlStr(Codigo) + Chr(13)
    SqlTmp = SqlTmp + "                                                   AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
    SqlTmp = SqlTmp + "                                                   AND   (" + Chr(13)
    SqlTmp = SqlTmp + "                                                            (" + Chr(13)
    SqlTmp = SqlTmp + "                                                             " + MSqlDat(DataBase) + " >= PromocaoInicio" + Chr(13)
    SqlTmp = SqlTmp + "                                                             AND " + Chr(13)
    SqlTmp = SqlTmp + "                                                             " + MSqlDat(DataBase) + " <= PromocaoFinal" + Chr(13)
    SqlTmp = SqlTmp + "                                                            )" + Chr(13)
    SqlTmp = SqlTmp + "                                                         )" + Chr(13)
    SqlTmp = SqlTmp + "                                                   ORDER BY PromocaoFinal ,PromocaoInicio DESC" + Chr(13)
    SqlTmp = SqlTmp + "                                                   )" + Chr(13)
    SqlTmp = SqlTmp + "                                   )" + Chr(13)
    SqlTmp = SqlTmp + "                    )" + Chr(13)
    SqlTmp = SqlTmp + "                    WHERE DataBase >=  " + MSqlDat(DataBase) + Chr(13)
    SqlTmp = SqlTmp + "                    ORDER BY DataBase, PromocaoFinal" + Chr(13)
    SqlTmp = SqlTmp + "          )" + Chr(13)
    SqlTmp = SqlTmp + " WHERE" + Chr(13)
    SqlTmp = SqlTmp + " ROWNUM = 1"
    If Promocao = False Then
        SqlTmp = " SELECT Codigo FROM CadEmpresa WHERE Codigo = " + MSqlStr("**")
    End If
    Set TblConsVerificaPrecoVenda = AbreTabela.SqlSELECT(SqlTmp)
    '****************************************************************************************************************************
    If TblConsVerificaPrecoVenda.EOF Then
       Set TblConsVerificaPrecoVenda = Nothing
       SqlTmp = " SELECT /*+ RULE */ Praticado" + Chr(13)
       SqlTmp = SqlTmp + "   FROM (" + Chr(13)
       SqlTmp = SqlTmp + "         SELECT Praticado  FROM CadProdutoCusto " + Chr(13)
       SqlTmp = SqlTmp + "         WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
       SqlTmp = SqlTmp + "         AND   Codigo  = " + MSqlStr(Codigo) + Chr(13)
       SqlTmp = SqlTmp + "         AND   Data  <= " + MSqlDat(DataBase) + Chr(13)
       SqlTmp = SqlTmp + "         ORDER BY Data DESC " + Chr(13)
       SqlTmp = SqlTmp + "        )" + Chr(13)
       SqlTmp = SqlTmp + " WHERE " + Chr(13)
       SqlTmp = SqlTmp + " ROWNUM = 1"
       Set TblConsVerificaPrecoVenda = AbreTabela.SqlSELECT(SqlTmp)
       '************************************************************************************************************************
       If TblConsVerificaPrecoVenda.EOF Then
           Set TblConsVerificaPrecoVenda = Nothing
           SqlTmp = " SELECT /*+ RULE */ Praticado" + Chr(13)
           SqlTmp = SqlTmp + "   FROM (" + Chr(13)
           SqlTmp = SqlTmp + "         SELECT Praticado  FROM CadProdutoCustoMor " + Chr(13)
           SqlTmp = SqlTmp + "         WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
           SqlTmp = SqlTmp + "         AND   Codigo  = " + MSqlStr(Codigo)
           SqlTmp = SqlTmp + "         AND   Data  <= " + MSqlDat(DataBase)
           SqlTmp = SqlTmp + "         ORDER BY Data DESC "
           SqlTmp = SqlTmp + "        )" + Chr(13)
           SqlTmp = SqlTmp + " WHERE " + Chr(13)
           SqlTmp = SqlTmp + " ROWNUM = 1"
           Set TblConsVerificaPrecoVenda = AbreTabela.SqlSELECT(SqlTmp)
           '************************************************************************************************************************
           If TblConsVerificaPrecoVenda.EOF Then
               Set TblConsVerificaPrecoVenda = Nothing
               GoTo PrecoPadrao:
           End If
       End If
    End If
    '****************************************************************************************************************************
    VerificarPrecoVenda = MVal(TblConsVerificaPrecoVenda(0))
    '****************************************************************************************************************************
    Set TblConsVerificaPrecoVenda = Nothing
    Exit Function
PrecoPadrao:
    VerificarPrecoVenda = 0
    SqlTmp = " SELECT Tabela " + Chr(13)
    SqlTmp = SqlTmp + " FROM CadProduto" + Chr(13)
    SqlTmp = SqlTmp + " WHERE " + Chr(13)
    SqlTmp = SqlTmp + " Codigo = " + MSqlStr(Codigo) + Chr(13)
    Set TblConsVerificaPrecoVenda = AbreTabela.SqlSELECT(SqlTmp)
    '****************************************************************************************************************************
    VerificarPrecoVenda = MVal(TblConsVerificaPrecoVenda(0))
    '****************************************************************************************************************************
    Set TblConsVerificaPrecoVenda = Nothing
    Exit Function
End Function
Public Function VerificarCustoDevol(ByVal CnpjCpf As String, ByVal Codigo As String, ByVal DataBase As String, Optional ByVal Empresa As String = "00", Optional ByVal DadosGems As Boolean = False) As Variant
    '****************************************************************************************************************************
    Dim SqlTmp As String
    '****************************************************************************************************************************
    Registro = "00000000"
    DocumentoData = "00/00/0000"
    Documento = "000000"
    DocumentoEspecie = ""
    DocumentoSerie = ""
    Unitario = 0
    '****************************************************************************************************************************
    SqlTmp = " SELECT * FROM ("
    SqlTmp = SqlTmp + " SELECT G.Registro,G.Documento,G.DocumentoEspecie,G.DocumentoSerie,G.DocumentoData,I.Total,I.Desconto,I.Quantidade,I.Embalagem" + Chr(13)
    SqlTmp = SqlTmp + " FROM  EstGems G,CadFornecedor F,EstGemsItem I" + Chr(13)
    SqlTmp = SqlTmp + " WHERE G.Registro = I.Registro " + Chr(13)
    SqlTmp = SqlTmp + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
    SqlTmp = SqlTmp + " AND   F.CnpjCpf = " + MSqlStr(CnpjCpf) + Chr(13)
    SqlTmp = SqlTmp + " AND   G.TipoGems  = " + MSqlStr("1") + Chr(13)
    SqlTmp = SqlTmp + " AND   G.Data  BETWEEN " + MSqlDat(CDate(DataBase) - 180) + " AND " + MSqlDat(DataBase) + Chr(13)
    SqlTmp = SqlTmp + " AND   G.ConferidoOk = " + MSqlStr("X") + Chr(13)
    SqlTmp = SqlTmp + " AND   I.Produto = " + MSqlStr(Codigo) + Chr(13)
    If Empresa <> "00" Then
       SqlTmp = SqlTmp + " AND   G.Empresa = " + MSqlStr(Empresa) + Chr(13)
    End If
    SqlTmp = SqlTmp + "         ORDER BY Data DESC " + Chr(13)
    SqlTmp = SqlTmp + "        )" + Chr(13)
    SqlTmp = SqlTmp + " WHERE " + Chr(13)
    SqlTmp = SqlTmp + " ROWNUM = 1"
    Set TblConsVerificarCustoDevol = AbreTabela.SqlSELECT(SqlTmp)
    If Not (TblConsVerificarCustoDevol.EOF) Then
        Registro = TblConsVerificarCustoDevol("Registro")
        DocumentoData = TblConsVerificarCustoDevol("DocumentoData")
        Documento = TblConsVerificarCustoDevol("Documento")
        DocumentoEspecie = TblConsVerificarCustoDevol("DocumentoEspecie")
        DocumentoSerie = TblConsVerificarCustoDevol("DocumentoSerie")
        Unitario = (MVal(TblConsVerificarCustoDevol("Total")) - MVal(TblConsVerificarCustoDevol("Desconto"))) / TblConsVerificarCustoDevol("Quantidade") / TblConsVerificarCustoDevol("Embalagem")
        If DadosGems = True Then
            VerificarCustoDevol = "REF.GEMS:" + Registro + "   " + DocumentoEspecie + " " + Documento + "/" + MNull(DocumentoSerie) + " " + CStr(Format(DocumentoData, "DD/MM/YYYY")) + " $" + CStr(Unitario)
        Else
            VerificarCustoDevol = Unitario
        End If
    Else
        VerificarCustoDevol = Unitario
    End If
    Set TblConsVerificarCustoDevol = Nothing
End Function
Public Sub Sendkeys(Text$, Optional wait As Boolean = False)
    Dim WshShell As Object
    Set WshShell = CreateObject("wscript.shell")
    WshShell.Sendkeys Text, wait
    Set WshShell = Nothing
End Sub

Public Function VerificarIpiTipi(ByVal Produto As String) As Double
    Dim SQLEmpVinc As String
    SQLEmpVinc = " SELECT T.Aliquota FROM CadProduto P,CadProdutoTipi T" + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " WHERE T.Codigo = P.Dip" + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " AND   P.Codigo = " + MSqlStr(Produto)
    Set TblConsIpiTipi = AbreTabela.SqlSELECT(SQLEmpVinc)
    VerificarIpiTipi = MVal(TblConsIpiTipi(0))
    Set TblConsIpiTipi = Nothing
End Function

Public Function VerificarCusto(ByVal CampoCadProdutoCusto As String, ByVal Codigo As String, ByVal Empresa As String, ByVal DataBase As String) As Double
    If IntegracaoTerceiros = True Then
            VerificarCusto = 0
            Exit Function
    End If
    '****************************************************************************************************************************
    Dim SqlTmp As String
    '****************************************************************************************************************************
    Tipo = CampoCadProdutoCusto
    '****************************************************************************************************************************
    SqlTmp = " SELECT " + Tipo + " FROM " + Chr(13)
    SqlTmp = SqlTmp + "        (" + Chr(13)
    SqlTmp = SqlTmp + "         SELECT " + Tipo + " FROM CadProdutoCusto " + Chr(13)
    SqlTmp = SqlTmp + "         WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
    SqlTmp = SqlTmp + "         AND   Codigo  = " + MSqlStr(Codigo) + Chr(13)
    SqlTmp = SqlTmp + "         AND   Data  <= " + MSqlDat(DataBase) + Chr(13)
    SqlTmp = SqlTmp + "         AND  " + Tipo + " > 0 " + Chr(13)
    SqlTmp = SqlTmp + "         ORDER BY Data DESC " + Chr(13)
    SqlTmp = SqlTmp + "        )" + Chr(13)
    SqlTmp = SqlTmp + " WHERE " + Chr(13)
    SqlTmp = SqlTmp + " ROWNUM = 1"
    Set TblConsVerificarCusto = AbreTabela.SqlSELECT(SqlTmp)
    '****************************************************************************************************************************
    If TblConsVerificarCusto.EOF Then
        Set TblConsVerificarCusto = Nothing
        '****************************************************************************************************************************
        SqlTmp = " SELECT " + Tipo + " FROM " + Chr(13)
        SqlTmp = SqlTmp + "        (" + Chr(13)
        SqlTmp = SqlTmp + "         SELECT " + Tipo + " FROM CadProdutoCustoMor " + Chr(13)
        SqlTmp = SqlTmp + "         WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
        SqlTmp = SqlTmp + "         AND   Codigo  = " + MSqlStr(Codigo) + Chr(13)
        SqlTmp = SqlTmp + "         AND   Data  <= " + MSqlDat(DataBase) + Chr(13)
        SqlTmp = SqlTmp + "         AND  " + Tipo + " > 0 " + Chr(13)
        SqlTmp = SqlTmp + "         ORDER BY Data DESC " + Chr(13)
        SqlTmp = SqlTmp + "        )" + Chr(13)
        SqlTmp = SqlTmp + " WHERE " + Chr(13)
        SqlTmp = SqlTmp + " ROWNUM = 1"
        Set TblConsVerificarCusto = AbreTabela.SqlSELECT(SqlTmp)
        '****************************************************************************************************************************
        If TblConsVerificarCusto.EOF Then
            Set TblConsVerificarCusto = Nothing
            VerificarCusto = 0
            Exit Function
        End If
        '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    VerificarCusto = MVal(TblConsVerificarCusto(0))
    Set TblConsVerificarCusto = Nothing
End Function
Public Sub CalculaCustoFatorProduto(Codigo As String, ReposicaoUn As Double, ReposicaoCx As Double, ReposicaoFator As Double)
    '****************************************************************************************************************************
    Dim SqlTmp As String
    Dim ReposicaoUnBase As Double
    ReposicaoUnBase = ReposicaoUn
    If ReposicaoFator <> 0 Then
       If Transfer = "PADRAO" Then
          ReposicaoCx = ReposicaoUn * ReposicaoFator
          Exit Sub
       End If
       If Left(Transfer, 3) = "SUB" Then
          ReposicaoUn = ReposicaoUn / MVal(Mid(Transfer, 4))
          ReposicaoCx = ReposicaoUnBase
          Exit Sub
       End If
       If Left(Transfer, 6) = "CABECA" Then
          ReposicaoCx = ReposicaoCx
          ReposicaoUn = ReposicaoCx / MVal(Mid(Transfer, 7))
          Exit Sub
       End If
    End If
    '****************************************************************************************************************
    SqlTmp = " SELECT Vinculo , Unidade , ConversorFator , ConversorUnidade , CompraFator FROM CadProduto" + Chr(13)
    SqlTmp = SqlTmp + " WHERE Codigo = " + MSqlStr(Codigo) + Chr(13)
    Set TblConsSQLTmp = AbreTabela.SqlSELECT(SqlTmp)
    CodigoCab = TblConsSQLTmp("Vinculo")
    UnidadeCod = TblConsSQLTmp("Unidade")
    ConversorFatorCod = TblConsSQLTmp("ConversorFator")
    ConversorUnidadeCod = TblConsSQLTmp("ConversorUnidade")
    CompraFatorCod = TblConsSQLTmp("CompraFator")
    Set ConversorFator = Nothing
    '****************************************************************************************************************
    SqlTmp = " SELECT Unidade , ConversorFator , ConversorUnidade , CompraFator FROM CadProduto" + Chr(13)
    SqlTmp = SqlTmp + " WHERE Codigo = " + AspTip + CodigoCab + AspTip + Chr(13)
    Set TblConsSQLTmp = AbreTabela.SqlSELECT(SqlTmp)
    UnidadeCab = TblConsSQLTmp("Unidade")
    ConversorFatorCab = TblConsSQLTmp("ConversorFator")
    ConversorUnidadeCab = TblConsSQLTmp("ConversorUnidade")
    CompraFatorCab = TblConsSQLTmp("CompraFator")
    Set ConversorFator = Nothing
    '****************************************************************************************************************
    If ConversorUnidadeCab = ConversorUnidadeCod And UnidadeCab = UnidadeCod And ConversorUnidadeCab <> UnidadeCod Then
       ReposicaoCx = ReposicaoUn * CompraFatorCod / ConversorFatorCod
       Transfer = "PADRAO"
    End If
    If ConversorUnidadeCab = ConversorUnidadeCod And UnidadeCab = UnidadeCod And ConversorUnidadeCab = UnidadeCod Then
        ReposicaoCx = ReposicaoCx
        ReposicaoUn = ReposicaoCx / (CompraFatorCod / ConversorFatorCod)
        Transfer = "CABECA" + CStr((CompraFatorCod / ConversorFatorCod))
    End If
    If ConversorUnidadeCab = ConversorUnidadeCod And UnidadeCab <> UnidadeCod Then
       ReposicaoCx = ReposicaoUn
       ReposicaoUn = ReposicaoCx / (CompraFatorCod / ConversorFatorCod)
       Transfer = "SUB" + CStr((CompraFatorCod / ConversorFatorCod))
    End If
    If ReposicaoUnBase <> 0 Then
       ReposicaoFator = ReposicaoCx / ReposicaoUnBase
    Else
       ReposicaoFator = 0
    End If
End Sub

