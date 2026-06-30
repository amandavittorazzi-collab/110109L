VERSION 5.00
Begin VB.Form FrmLivAjusteViewFiscais 
   Caption         =   "Ajustes View Fiscais"
   ClientHeight    =   3135
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   4680
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   3135
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "FrmLivAjusteViewFiscais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Origem As String
Dim RegApur As String
Dim SimplesCst090 As String
Private Sub Form_Load()
    Me.Height = 0
    Me.Width = 0
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Origem = Transfer
    '****************************************************************************************************************************
    SQL = "SELECT RegApur,SimplesCst090 FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    RegApur = MNull(TblCons("RegApur"))
    SimplesCst090 = MNull(TblCons("SimplesCst090"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Ajustar
    '****************************************************************************************************************************
    If UCase(Origem) = UCase("Ajustar") Then
        MsgBox "Ajustado com Sucesso" + Chr(13) + Chr(13) + "EMPRESA : " + TblWorkEmp("Empresa") + " ...", vbInformation, "Atenção !!!"
    End If
    '****************************************************************************************************************************
End Sub
Private Sub Ajustar()
    '****************************************************************************************************************************
    If CDate(TblWorkEmp("Data")) < CDate("01/05/2017") And Transfer <> "AJUSTAR" Then
        Transfer = ""
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    Transfer = ""
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT RegApur FROM LivCadEmpresa Where Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    RegimeApuracao = TblCadEmpresa("RegApur") '0-Simples   1-Presumido  2-Lucro Real
    Set TblCadEmpresa = Nothing
    '****************************************************************************************************************************
    SQL = "  DELETE EstGemsFiscais" + Chr(13)
    SQL = SQL + "  WHERE Registro IN(" + Chr(13)
    SQL = SQL + "                    SELECT Registro" + Chr(13)
    SQL = SQL + "                    FROM   EstGems" + Chr(13)
    SQL = SQL + "                    WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND    Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ELIMINANDO VIEW FISCAIS ******************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGemsFiscais (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Aliquota," + Chr(13)
        SQL = SQL + " AliquotaSimples," + Chr(13)
        SQL = SQL + " IcmsBase," + Chr(13)
        SQL = SQL + " IcmsBaseSimples," + Chr(13)
        SQL = SQL + " IcmsSt," + Chr(13)
        SQL = SQL + " IcmsIsento," + Chr(13)
        SQL = SQL + " IcmsOutras," + Chr(13)
        SQL = SQL + " Cst," + Chr(13)
        SQL = SQL + " ReducaoIcms," + Chr(13)
        SQL = SQL + " IpiBase," + Chr(13)
        SQL = SQL + " IpiIsento," + Chr(13)
        SQL = SQL + " IpiOutras," + Chr(13)
        SQL = SQL + " IpiCredito," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Cfop," + Chr(13)
        SQL = SQL + " Decreto," + Chr(13)
        SQL = SQL + " IpiImposto," + Chr(13)
        SQL = SQL + " IcmsImposto," + Chr(13)
        SQL = SQL + " IcmsImpostoSimples," + Chr(13)
        SQL = SQL + " PisBase," + Chr(13)
        SQL = SQL + " Pis," + Chr(13)
        SQL = SQL + " CofinsBase," + Chr(13)
        SQL = SQL + " Cofins," + Chr(13)
        SQL = SQL + " ValorIcmsDifal," + Chr(13)
        SQL = SQL + " AliqSaida," + Chr(13)
        SQL = SQL + " AliqEntrada," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " Fecp," + Chr(13)
        SQL = SQL + " FecpSt)" + Chr(13)
        SQL = SQL + " SELECT I.Registro                                                      AS Registro," + Chr(13)
        If RegimeApuracao <> "0" Then
            SQL = SQL + "         I.Icms                                                     AS Aliquota," + Chr(13)
            SQL = SQL + "         0                                                          AS AliquotaSimples," + Chr(13)
            SQL = SQL + "         SUM(I.BaseIcms)                                            AS IcmsBase," + Chr(13)
            SQL = SQL + "         SUM(I.BaseIcms_Simples)                                    AS IcmsBaseSimples," + Chr(13)
            SQL = SQL + "         SUM(NVL(I.ValorIcmsSt,0) +  NVL(I.FecpSt,0))               AS IcmsSt," + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                   FROM LivSTributaria" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                              WHERE Tipo = 'IS'" + Chr(13)
            Else
                SQL = SQL + "                              WHERE TipoSimples = 'IS'" + Chr(13)
            End If
            SQL = SQL + "                                )" + Chr(13)
            SQL = SQL + "                     )" + Chr(13)
            SQL = SQL + "              ), 0)" + Chr(13)
            SQL = SQL + "         +" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi-Vi.BaseIcms - NVL(Vi.DespAcesNT,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND NVL(Vi.Reducao, 0)<>0" + Chr(13)
            SQL = SQL + "                 AND Vi.BaseIcms > 0" + Chr(13)
            SQL = SQL + "            ), 0)" + Chr(13)
            SQL = SQL + "         -" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND Substr(Vi.Cst,2) in ('20', '70')" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "                 AND (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "            ), 0)" + Chr(13)
            SQL = SQL + "         -" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = VI.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20', '70')" + Chr(13)
            SQL = SQL + "            ), 0)                                                                     AS IcmsIsento," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) + NVL(Vi.DespAcesNT,0) + NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGems Vg," + Chr(13)
            SQL = SQL + "                     EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vg.Registro = Vi.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND (Vi.BaseIcms = 0 AND Vi.Baseicms_Simples = 0)" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                  FROM LivSTributaria" + Chr(13)
            SQL = SQL + "                                 WHERE Codigo <> '500'" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                               AND Tipo IN ('OU','ST')" + Chr(13)
            Else
                SQL = SQL + "                               AND TipoSimples IN ('OU','ST')" + Chr(13)
            End If
            SQL = SQL + "                               )" + Chr(13)
            SQL = SQL + "                     OR   Vi.Reducao = 0 And Vi.Cst = '051' And Vi.BaseIcms = 0" + Chr(13)
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + "              AND    SUBSTR(VI.Cst,2,2) NOT IN ('10','70')" + Chr(13)
            SQL = SQL + "            ),0)       " + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(NVL(Vi.RegimeArtigo6Epta,0))" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "            ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.DespAcesNT)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND (NVL(Vi.Reducao, 0) <> 0 AND Vi.BaseIcms > 0 OR SUBSTR(VI.Cst,2) NOT IN ('10','70'))" + Chr(13)
            SQL = SQL + "            ),0)" + Chr(13)
            SQL = SQL + "         +" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total - Vi.BaseIcms - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND Substr(Vi.Cst,2) IN ('10','70')" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = 0" + Chr(13)
            SQL = SQL + "                 AND ((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) > 0 OR NVL(Vi.ValorStNaoDestacado,0) > 0)" + Chr(13)
            SQL = SQL + "             ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.Total,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst,2) = '60'" + Chr(13)
            SQL = SQL + "                 AND (Vi.ValorIcmsSt + Vi.ValorStNaoDestacado) = 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.Segfrete,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop,2) IN ('202','411')" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Nvl(VI.Total, 0) - (Nvl(VI.BaseIcms,0)))" + Chr(13)
            SQL = SQL + "               FROM EstgemsItem VI" + Chr(13)
            SQL = SQL + "              WHERE VI.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND VI.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND VI.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND VI.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                AND VI.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND SUBSTR(VI.Cst, 2) = '00'" + Chr(13)
            SQL = SQL + "                AND VI.Desconto = 0" + Chr(13)
            SQL = SQL + "                AND VI.DespAcesNt = 0" + Chr(13)
            SQL = SQL + "                AND VI.ValorIcmsDiferido = 0" + Chr(13)
            SQL = SQL + "                AND SUBSTR(VI.Cfop, 2) = '202'" + Chr(13)
            SQL = SQL + "             ),0)" + Chr(13)
            SQL = SQL + "                                                                    AS IcmsOutras," + Chr(13)
            SQL = SQL + "        I.Cst                                                       AS Cst," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - Vi.Ipi - Vi.BaseIcms)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND NVL(Vi.Reducao, 0) <> 0" + Chr(13)
            SQL = SQL + "                AND Vi.BaseIcms > 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        -" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "              FROM  EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst IN ('020','051')" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "              AND   Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "              AND   (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        -" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = Vi.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Icms = I.Icms" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20','51', '70')" + Chr(13)
            SQL = SQL + "              ), 0)                                                 AS ReducaoIcms," + Chr(13)
        Else
            SQL = SQL + "       0 AS Aliquota," + Chr(13)
            SQL = SQL + "       0 AS AliquotaSimples," + Chr(13)
            SQL = SQL + "       0 AS IcmsBase," + Chr(13)
            SQL = SQL + "       0 AS IcmsBaseSimples," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0))) FROM EstGemsItem Vi WHERE Vi.Registro = I.Registro),0) AS IcmsSt," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT) FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples = 'IS'),0) AS IcmsIsento," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT +  NVL(Vi.RegimeArtigo6Epta,0)) ) FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples IN('OU','ST')),0) AS IcmsOutras," + Chr(13)
            SQL = SQL + "       I.Cst," + Chr(13)
            SQL = SQL + "       0                                                        AS ReducaoIcms," + Chr(13)
        End If
        SQL = SQL + "        0                                                           AS IpiBase," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiIsento," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiOutras," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Ipi)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ),0)                                                    AS IpiCredito," + Chr(13)
        SQL = SQL + "        G.TipoMovimento                                             AS TipoMovimento," + Chr(13)
        SQL = SQL + "        I.Cfop                                                      AS Cfop," + Chr(13)
        SQL = SQL + "        '0000'                                                      AS Decreto," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Ipi)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS IpiImposto," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.ValorIcms)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS IcmsImposto," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.ValorIcms_Simples)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS IcmsImpostoSimples," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.PisBase)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "             ), 0)                                                  AS PisBase," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Pis)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS Pis," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.CofinsBase)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS CofinsBase," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Cofins)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                  AS Cofins," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.ValorIcmsDifal)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                  AS ValorIcmsDifal," + Chr(13)
        SQL = SQL + "        MAX(NVL(I.AliqSaida,0))                                    AS AliqSaida," + Chr(13)
        SQL = SQL + "        MAX(NVL(I.AliqEntrada,0))                                  AS AliqEntrada," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(DECODE(NVL(Vi.Icms_Simples,0),0,0,NVL(Vi.SegFrete,0)))" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst  = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                   AS SegFrete," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.Fecp)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                  AS Fecp," + Chr(13)
        SQL = SQL + "        NVL((SELECT SUM(Vi.FecpSt)" + Chr(13)
        SQL = SQL + "             FROM   EstGemsItem Vi" + Chr(13)
        SQL = SQL + "             WHERE  Vi.Registro = I.Registro" + Chr(13)
        SQL = SQL + "             AND    Vi.Icms = I.Icms" + Chr(13)
        SQL = SQL + "             AND    Vi.Cfop = I.Cfop" + Chr(13)
        SQL = SQL + "             AND    Vi.Cst = I.Cst" + Chr(13)
        SQL = SQL + "             AND    Vi.Reducao = I.Reducao" + Chr(13)
        SQL = SQL + "            ), 0)                                                  AS FecpSt" + Chr(13)
        SQL = SQL + " FROM   EstGems G," + Chr(13)
        SQL = SQL + "        EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
        '************************************************************************************************************************
        '************************************************ SOMENTE ESTA PARTE SERÁ DIFERENTE *************************************
        '************************************************************************************************************************
        SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND    G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + "          I.Registro," + Chr(13)
        SQL = SQL + "          I.Icms," + Chr(13)
        SQL = SQL + "          G.TipoMovimento," + Chr(13)
        SQL = SQL + "          I.Cfop," + Chr(13)
        SQL = SQL + "          I.Cst," + Chr(13)
        SQL = SQL + "          I.Reducao," + Chr(13)
        SQL = SQL + "          G.ValorContabil," + Chr(13)
        SQL = SQL + "          G.SituacaoDocFiscal" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE EstGemsFiscais SET" + Chr(13)
        SQL = SQL + " AliquotaSimples = 0," + Chr(13)
        SQL = SQL + " IcmsBaseSimples = NVL(IcmsBaseSimples,0)," + Chr(13)
        SQL = SQL + " IcmsImpostoSimples = NVL(IcmsImpostoSimples,0)" + Chr(13)
        '************************************************************************************************************************
        '************************************************ SOMENTE ESTA PARTE SERÁ DIFERENTE *************************************
        '************************************************************************************************************************
        SQL = SQL + " WHERE Registro IN (SELECT Registro FROM   EstGems" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE EstGemsFiscais F SET" + Chr(13)
        SQL = SQL + " F.AliquotasImples = (SELECT Max (NVL (I.Icms_Simples,0))" + Chr(13)
        SQL = SQL + "                      FROM   EstGemsItem I" + Chr(13)
        SQL = SQL + "                      WHERE F.Registro = I.Registro" + Chr(13)
        '************************************************************************************************************************
        '************************************************ SOMENTE ESTA PARTE SERÁ DIFERENTE *************************************
        '************************************************************************************************************************
        SQL = SQL + "                      AND   I.Registro IN (SELECT Registro FROM   EstGems" + Chr(13)
        SQL = SQL + "                                           WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                           AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "                                          )" + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + "                      AND   NVL (I.BaseIcms_Simples,0) <>0" + Chr(13)
        SQL = SQL + "                     )" + Chr(13)
        SQL = SQL + " WHERE NVL (F.IcmsBaseSimples,0) <>0" + Chr(13)
       '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** FIM DO ELIMINANDO VIEW FISCAIS ***********************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        '******************************************** EMPRESA SIMPLES NACIONAL **************************************************
        '************************************************************************************************************************
        ' FEITO NO LINNER POIS NO SUPERUS NÃO TINHA CONDIÇÕES DE FAZER - DARLAN 13/04/2017
        '************************************************************************************************************************
        If RegApur = 0 And SimplesCst090 <> "" Then
            '********************************************************************************************************************
            SQL = " UPDATE VendaPedidoItem SET" + Chr(13)
            SQL = SQL + " Icms = 0," + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " ValorIcms = 0," + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'" + Chr(13)
            SQL = SQL + " WHERE Registro IN (SELECT Registro FROM VendaPedido WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND    DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + ")" + Chr(13)
            SQL = SQL + " AND   Icms <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " UPDATE VendaPedido SET" + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " BaseIcms = 0," + Chr(13)
            SQL = SQL + " Icms = 0" + Chr(13)
            SQL = SQL + " WHERE Registro IN (SELECT Registro FROM VendaPedido WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND    DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " UPDATE VendaPedidoFiscais SET" + Chr(13)
            SQL = SQL + " Cst = '090'," + Chr(13)
            SQL = SQL + " Cfop  = '5949'," + Chr(13)
            SQL = SQL + " IcmsOutras = IcmsBase," + Chr(13)
            SQL = SQL + " Aliquota = 0," + Chr(13)
            SQL = SQL + " IcmsBase = 0," + Chr(13)
            SQL = SQL + " IcmsImposto = 0" + Chr(13)
            SQL = SQL + " WHERE Registro IN (SELECT Registro FROM VendaPedido WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND    DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + ")" + Chr(13)
            SQL = SQL + " AND   Aliquota <> 0" + Chr(13)
            SQL = SQL + " AND   Cfop IN ('5101', '5102', '5103', '5104', '5107', '5108', '5111', '5116', '5117', '5118', '5120', '5405', '5655', '5656', '6101', '6102', '6103', '6107', '6108', '6117', '6120', '6405', '6655', '6656', '5403', '6403')"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
       End If
        '************************************************************************************************************************
        '***************************************** FIM DO ELIMINANDO VIEW FISCAIS ***********************************************
        '************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Unload Me
End Sub





