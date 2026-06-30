Attribute VB_Name = "Modulo_Global"
Public Function PB_001(ByRef Empresa As String)
     PB_001 = FuncoesGlobalBibl000.Mod_PB_001(Comando, Arquivo, Empresa)
End Function
Public Function PrecoArredondado(ByVal Preco As String) As Double
     PrecoArredondado = FuncoesGlobalBibl000.Mod_PrecoArredondado(Preco)
End Function
Public Function SqlChr(Valor As String) As String
    SqlChr = FuncoesGlobalBibl000.Mod_SqlChr(Valor)
End Function
Public Sub NvlGems()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Dim Inicial                                                                     As Date
    Dim Final                                                                       As Date
    '*****************************************************************************************************************************
    Inicial = MDataPri(TblWorkEmp("Data"))
    Final = MDataUlt(TblWorkEmp("Data"))
    '*****************************************************************************************************************************
    SQL = " UPDATE EstGemsItem SET" + Chr(13)
    SQL = SQL + " ValorSt = NVL (ValorSt,0) ," + Chr(13)
    SQL = SQL + " BaseSt = NVL (BaseSt,0) ," + Chr(13)
    SQL = SQL + " IcmsSt = NVL (IcmsSt,0) ," + Chr(13)
    SQL = SQL + " ValorIcms = NVL (ValorIcms,0) ," + Chr(13)
    SQL = SQL + " AliquotaPis = NVL (AliquotaPis,0) ," + Chr(13)
    SQL = SQL + " AliquotaCofins = NVL (AliquotaCofins,0) ," + Chr(13)
    SQL = SQL + " ValorStNaoDestacado = NVL (ValorStNaoDestacado,0) ," + Chr(13)
    SQL = SQL + " BaseIcmsStRec = NVL (BaseIcmsStRec,0) ," + Chr(13)
    SQL = SQL + " IcmsStRec = NVL (IcmsStRec,0) ," + Chr(13)
    SQL = SQL + " CatIcmsSt = NVL (CatIcmsSt,'0') ," + Chr(13)
    SQL = SQL + " IcmsDest = NVL (IcmsDest,0) ," + Chr(13)
    SQL = SQL + " IcmsRemet = NVL (IcmsRemet,0) ," + Chr(13)
    SQL = SQL + " Fecp = NVL (Fecp,0) ," + Chr(13)
    SQL = SQL + " IcmsDeson = NVL (IcmsDeson,0) ," + Chr(13)
    SQL = SQL + " DespAcesNt = NVL (DespAcesNt,0) ," + Chr(13)
    SQL = SQL + " FecpSt = NVL (FecpSt,0) ," + Chr(13)
    SQL = SQL + " Fem = NVL (Fem,0) ," + Chr(13)
    SQL = SQL + " FemBase = NVL (FemBase,0) ," + Chr(13)
    SQL = SQL + " FemAliquota = NVL (FemAliquota,0) ," + Chr(13)
    SQL = SQL + " Icms_Simples = NVL (Icms_Simples,0) ," + Chr(13)
    SQL = SQL + " BaseIcms_Simples = NVL (BaseIcms_Simples,0) ," + Chr(13)
    SQL = SQL + " ValorIcms_Simples = NVL (ValorIcms_Simples,0) ," + Chr(13)
    SQL = SQL + " ValorIcmsDifal = NVL (ValorIcmsDifal,0)" + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro" + Chr(13)
    SQL = SQL + "                    FROM   EstGems" + Chr(13)
    SQL = SQL + "                    WHERE Data " + MSqlDatBt(Inicial, Final) + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE EstGemsFiscais SET" + Chr(13)
    SQL = SQL + " ReducaoIcms = NVL (ReducaoIcms,0) ," + Chr(13)
    SQL = SQL + " AliquotaSimples = NVL (AliquotaSimples,0) ," + Chr(13)
    SQL = SQL + " IcmsBaseSimples = NVL (IcmsBaseSimples,0) ," + Chr(13)
    SQL = SQL + " IcmsImpostoSimples = NVL (IcmsImpostoSimples,0) ," + Chr(13)
    SQL = SQL + " ValorIcmsDifal = NVL (ValorIcmsDifal,0) ," + Chr(13)
    SQL = SQL + " SegFrete = NVL (SegFrete,0)" + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro" + Chr(13)
    SQL = SQL + "                    FROM   EstGems" + Chr(13)
    SQL = SQL + "                    WHERE Data " + MSqlDatBt(Inicial, Final) + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub


