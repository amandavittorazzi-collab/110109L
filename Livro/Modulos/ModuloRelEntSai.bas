Attribute VB_Name = "ModuloRelEntSai"
Global FormName As Form
Sub Criar_LivEntradaRel()
    FormName.Caption = "Criando " + "T" + UsuarioCodigo + "_LivEntradaRel"
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    '********************************************* CFOP **************************************************************************
    '*****************************************************************************************************************************
    If FormName.ListaCfop.ListCount <> 0 Then
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroCfopTmp"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroCfopTmp" + Chr(13)
        SQL = SQL + " (Cfop   VARCHAR2(4))"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        For A = 0 To FormName.ListaCfopSelecionado.ListCount - 1
            SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_FiltroCfopTmp SELECT " + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4)) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
        Next A
        '*************************************************************************************************************************
        SQL = " CREATE INDEX IX_Cfop ON " + "T" + UsuarioCodigo + "_FiltroCfopTmp (Cfop) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    '********************************************* ESPECIE ***********************************************************************
    '*****************************************************************************************************************************
    If FormName.ListaEspecie.ListCount <> 0 Then
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroEspecieTmp"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroEspecieTmp" + Chr(13)
        SQL = SQL + " (Especie   VARCHAR2(2))"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        For A = 0 To FormName.ListaEspecieSelecionado.ListCount - 1
            SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_FiltroEspecieTmp SELECT " + MSqlStr(Left(FormName.ListaEspecieSelecionado.List(A), 2)) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
        Next A
        '*************************************************************************************************************************
        SQL = " CREATE INDEX IX_Especie ON " + "T" + UsuarioCodigo + "_FiltroEspecieTmp (Especie) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    '********************************************* TIPOMOVIMENTO *****************************************************************
    '*****************************************************************************************************************************
    If FormName.ListaTipoMovimento.ListCount <> 0 Then
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp" + Chr(13)
        SQL = SQL + " (TipoMovimento   VARCHAR2(3))"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        For A = 0 To FormName.ListaTipoMovimentoSelecionado.ListCount - 1
            SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp SELECT " + MSqlStr(Left(FormName.ListaTipoMovimentoSelecionado.List(A), 3)) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
        Next A
        '*************************************************************************************************************************
        SQL = " CREATE INDEX IX_TipoMovimento ON " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp (TipoMovimento) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    '********************************************* FORNECEDOR ********************************************************************
    '*****************************************************************************************************************************
    If FormName.ListaFornecedor.ListCount <> 0 Then
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroFornecedorTmp"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroFornecedorTmp" + Chr(13)
        SQL = SQL + " (Fornecedor   VARCHAR2(7))"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        For A = 0 To FormName.ListaFornecedorSelecionado.ListCount - 1
            SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_FiltroFornecedorTmp SELECT " + MSqlStr(Right(FormName.ListaFornecedorSelecionado.List(A), 7)) + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
        Next A
        '*************************************************************************************************************************
        SQL = " CREATE INDEX IX_Fornecedor ON " + "T" + UsuarioCodigo + "_FiltroFornecedorTmp (Fornecedor) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivEntradaRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_LivEntradaRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivEntradaTmp" + Chr(13)
    '*****************************************************************************************************************************
    OkWhere = False
    If FormName.ListaCfop.ListCount <> 0 Then
        If OkWhere = False Then
            OkWhere = True
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " LivEntradaTmp.Cfop IN (SELECT Cfop FROM " + "T" + UsuarioCodigo + "_FiltroCfopTmp)" + Chr(13)
    End If
    If FormName.ListaEspecie.ListCount <> 0 Then
        If OkWhere = False Then
            OkWhere = True
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " LivEntradaTmp.Especie IN (SELECT Especie FROM " + "T" + UsuarioCodigo + "_FiltroEspecieTmp)" + Chr(13)
    End If
    If FormName.ListaTipoMovimento.ListCount <> 0 Then
        If OkWhere = False Then
            OkWhere = True
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " LivEntradaTmp.TipoMovimento IN (SELECT TipoMovimento FROM " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp)" + Chr(13)
    End If
    If FormName.ListaFornecedor.ListCount <> 0 Then
        If OkWhere = False Then
            OkWhere = True
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " LivEntradaTmp.Fornecedor IN (SELECT Fornecedor FROM " + "T" + UsuarioCodigo + "_FiltroFornecedorTmp)"
    End If
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
   ' EXCLUIR OS DUPLICADOS
    '*****************************************************************************************************************************
    If SuperusIntegracao = False Then
        SQL = " DELETE " + "T" + UsuarioCodigo + "_LivEntradaRel" + Chr(13)
        SQL = SQL + " WHERE ROWID IN (" + Chr(13)
        SQL = SQL + "                 SELECT ID" + Chr(13)
        SQL = SQL + "                 FROM (" + Chr(13)
        SQL = SQL + "                       SELECT Registro, Empresa, Decreto, DataEntrada, DataEmissao, Especie, Serie, SubSerie, Fornecedor, TipoMovimento,ROWID AS ID FROM " + "T" + UsuarioCodigo + "_LivEntradaRel" + Chr(13)
        SQL = SQL + "                       MINUS" + Chr(13)
        SQL = SQL + "                       SELECT Registro, Empresa, Decreto, DataEntrada, DataEmissao, Especie, Serie, SubSerie, Fornecedor, TipoMovimento,Max(ROWID) AS ID FROM " + "T" + UsuarioCodigo + "_LivEntradaRel GROUP BY Registro, Empresa, Decreto, DataEntrada, DataEmissao, Especie, Serie, SubSerie, Fornecedor, TipoMovimento" + Chr(13)
        SQL = SQL + "                     )" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
    End If
End Sub
Sub Criar_LivSaldoApuRel()
    FormName.Caption = "Criando " + "T" + UsuarioCodigo + "_LivSaldoApuRel"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    Empresa = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    '*************************** CFOP *******************************************************************************************
    '****************************************************************************************************************************
    If FormName.ListaCfopSelecionado.ListCount <> 0 Then
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroCfopTmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroCfopTmp" + Chr(13)
        SQL = SQL + " (Cfop   VARCHAR2(4))"
        AbreTabela.SqlSELECT (SQL)
        SqlLdrBuf = 1
        '****************************************************************************************************************************
        Call SqlLdrCtl(UsuarioOracle, "FiltroCfopTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
        '****************************************************************************************************************************
        For A = 0 To FormName.ListaCfopSelecionado.ListCount - 1
            Print #SqlLdrBuf, Left(FormName.ListaCfopSelecionado.List(A), 4)
        Next A
        '****************************************************************************************************************************
        Close SqlLdrBuf
        Call SqlLdrExe("C:\LINNER\Control.Txt")
        '********************************************************************************************************************
        '******************************************************************************************************************
        SQL = " CREATE INDEX IX_Cfop ON " + "T" + UsuarioCodigo + "_FiltroCfopTmp (Cfop) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
    End If
    '********************************************************************************************************************
    '********************************************************************************************************************
    '********************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuAliqRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuAlUfRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaldoApuRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApu WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaldoApuAliqRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApuAliq WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaldoApuAlUfRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApuAlUf WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaldoApuCfopRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApuCfop WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    OkWhere = True
    If FormName.ListaCfopSelecionado.ListCount <> 0 Then
        If OkWhere = False Then
            OkWhere = True
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " LivSaldoApuCfop.Cfop IN (SELECT Cfop FROM " + "T" + UsuarioCodigo + "_FiltroCfopTmp)" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaldoApuCfopUfRel"
    SQL = SQL + " AS SELECT * FROM LivSaldoApuCfopUf WHERE Empresa = " + MSqlStr(Empresa) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    OkWhere = True
    If FormName.ListaCfopSelecionado.ListCount <> 0 Then
        If OkWhere = False Then
            OkWhere = True
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " LivSaldoApuCfopUf.Cfop IN (SELECT Cfop FROM " + "T" + UsuarioCodigo + "_FiltroCfopTmp)" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    'inicio alteração vinicius
    Call Soma_st_ipi
    Call Soma_st_ipi_uf
End Sub
Private Sub Soma_st_ipi()
    ' funçao criada por Vinicius para dar um update no campo outrasentradas com a soma do ipi e st
    Dim vr_outras As Double
    Dim vr_ipi As Double
    Dim vr_st As Double
    Dim tblcons2 As Recordset
    Dim sqlv As String
    Dim tblcons3 As Recordset
    Dim sqlv2 As String
    Dim sqlv3 As String
    '************************************** ENTRADAS **************************************
    vr_outras = 0
    vr_ipi = 0
    vr_st = 0
    sqlv = "SELECT * FROM LivSaldoApuCfoprel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
    Do While Not tblcons2.EOF
    'If tblcons2("CFOP") = "1403" Then  --> para teste
    'A = A
    'End If
    vr_outras = 0
    vr_outras = CDbl(tblcons2("OUTRASENT"))
    sqlv2 = "select sum(icmsst), sum(impostoipi) FROM Liventradaapu where Cfop = " + AspTip + tblcons2("CFOP") + AspTip
    sqlv2 = sqlv2 + "AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
    sqlv2 = sqlv2 + "AND DataEntrada BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
    Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
    If IsNull(tblcons3("sum(impostoipi)")) = True Then
        vr_ipi = 0
    Else
        vr_ipi = CDbl(tblcons3("sum(impostoipi)"))
    End If
    If IsNull(tblcons3("sum(icmsst)")) = True Then
        vr_st = 0
    Else
        vr_st = CDbl(tblcons3("sum(icmsst)"))
    End If
    Set tblcons3 = Nothing
    vr_outras = vr_outras + vr_ipi + vr_st
    sqlv3 = "UPDATE LivSaldoApuCfoprel SET Outrasent = " + MSqlNum(vr_outras)
    sqlv3 = sqlv3 + " WHERE Cfop = " + AspTip + tblcons2("CFOP") + AspTip
    sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
    AbreTabela.SqlSELECT (sqlv3)
    vr_ipi = 0
    vr_st = 0
    'Set tblcons3 = Nothing
    tblcons2.MoveNext
    Loop
    Set tblcons2 = Nothing
    '************************************** ENTRADAS CFOP/UF**************************************
    vr_outras = 0
    vr_ipi = 0
    vr_st = 0
    sqlv = "SELECT * FROM LivSaldoApuCfopUfRel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
    Do While Not tblcons2.EOF
    'If tblcons2("CFOP") = "1403" Then  --> para teste
    'A = A
    'End If
    vr_outras = 0
    vr_outras = CDbl(tblcons2("OUTRASENT"))
    sqlv2 = " Select SUM(icmsst), sum(impostoipi) FROM LiventradaApu where Cfop = " + MSqlStr(tblcons2("CFOP")) + Chr(13)
    sqlv2 = sqlv2 + " AND Uf = " + MSqlStr(tblcons2("Uf")) + Chr(13)
    sqlv2 = sqlv2 + " AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
    sqlv2 = sqlv2 + " AND DataEntrada BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
    Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
    If IsNull(tblcons3("sum(impostoipi)")) = True Then
        vr_ipi = 0
    Else
        vr_ipi = CDbl(tblcons3("sum(impostoipi)"))
    End If
    If IsNull(tblcons3("sum(icmsst)")) = True Then
        vr_st = 0
    Else
        vr_st = CDbl(tblcons3("sum(icmsst)"))
    End If
    Set tblcons3 = Nothing
    vr_outras = vr_outras + vr_ipi + vr_st
    sqlv3 = "UPDATE LivSaldoApuCfopUfRel SET Outrasent = " + MSqlNum(vr_outras)
    sqlv3 = sqlv3 + " WHERE Cfop = " + AspTip + tblcons2("CFOP") + AspTip
    sqlv3 = sqlv3 + " AND Uf = " + MSqlStr(tblcons2("Uf")) + Chr(13)
    sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
    AbreTabela.SqlSELECT (sqlv3)
    vr_ipi = 0
    vr_st = 0
    tblcons2.MoveNext
    Loop
    Set tblcons2 = Nothing
    '*************************************** SAÍDAS ***********************************
    vr_outras = 0
    vr_ipi = 0
    vr_st = 0
    sqlv = "SELECT * FROM LivSaldoApuCfoprel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
    Do While Not tblcons2.EOF
    '            If tblcons2("CFOP") = "5202" Then
    '            A = A
    '            End If
    If tblcons2("CFOP") <> "5405" Then
        vr_outras = 0
        vr_outras = CDbl(tblcons2("OUTRASSAI"))
        sqlv2 = "select sum(icmsst), sum(impostoipi) FROM Livsaidaapu where Cfop = " + AspTip + tblcons2("CFOP") + AspTip
        sqlv2 = sqlv2 + "AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
        sqlv2 = sqlv2 + "AND DataEmissao BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
        Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
        If IsNull(tblcons3("sum(impostoipi)")) = True Then
            vr_ipi = 0
        Else
            vr_ipi = CDbl(tblcons3("sum(impostoipi)"))
        End If
        If IsNull(tblcons3("sum(icmsst)")) = True Then
            vr_st = 0
        Else
            vr_st = CDbl(tblcons3("sum(icmsst)"))
        End If
        Set tblcons3 = Nothing
        vr_outras = vr_outras + vr_ipi + vr_st
        sqlv3 = "UPDATE LivSaldoApuCfoprel SET Outrassai = " + MSqlNum(vr_outras)
        sqlv3 = sqlv3 + " WHERE Cfop = " + AspTip + tblcons2("CFOP") + AspTip
        sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
        AbreTabela.SqlSELECT (sqlv3)
        vr_ipi = 0
        vr_st = 0
    End If
    tblcons2.MoveNext
    Loop
    Set tblcons2 = Nothing
    '*************************************** SAÍDAS CFOP/UF***********************************
    vr_outras = 0
    vr_ipi = 0
    vr_st = 0
    sqlv = "SELECT * FROM LivSaldoApuCfopUfRel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
    Do While Not tblcons2.EOF
    '            If tblcons2("CFOP") = "5202" Then
    '            A = A
    '            End If
    If tblcons2("CFOP") <> "5405" Then
        vr_outras = 0
        vr_outras = CDbl(tblcons2("OUTRASSAI"))
        sqlv2 = "select sum(icmsst), sum(impostoipi) FROM Livsaidaapu where Cfop = " + AspTip + tblcons2("CFOP") + AspTip
        sqlv2 = sqlv2 + " AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
        sqlv2 = sqlv2 + " AND Uf=" + MSqlStr(tblcons2("Uf")) + Chr(13)
        sqlv2 = sqlv2 + " AND DataEmissao BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
        Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
        If IsNull(tblcons3("sum(impostoipi)")) = True Then
            vr_ipi = 0
        Else
            vr_ipi = CDbl(tblcons3("sum(impostoipi)"))
        End If
        If IsNull(tblcons3("sum(icmsst)")) = True Then
            vr_st = 0
        Else
            vr_st = CDbl(tblcons3("sum(icmsst)"))
        End If
        Set tblcons3 = Nothing
        vr_outras = vr_outras + vr_ipi + vr_st
        sqlv3 = "UPDATE LivSaldoApuCfopUfRel SET Outrassai = " + MSqlNum(vr_outras)
        sqlv3 = sqlv3 + " WHERE Cfop = " + AspTip + tblcons2("CFOP") + AspTip
        sqlv3 = sqlv3 + " AND Uf=" + MSqlStr(tblcons2("Uf")) + Chr(13)
        sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
        AbreTabela.SqlSELECT (sqlv3)
        vr_ipi = 0
        vr_st = 0
    End If
    tblcons2.MoveNext
    Loop
    Set tblcons2 = Nothing
End Sub
Private Sub Soma_st_ipi_uf()
    ' funçao criada por Vinicius para dar um update no campo outrasentradas com a soma do ipi e st
    Dim vr_outras As Double
    Dim vr_ipi As Double
    Dim vr_st As Double
    Dim tblcons2 As Recordset
    Dim sqlv As String
    Dim tblcons3 As Recordset
    Dim sqlv2 As String
    Dim sqlv3 As String
    '*************************************** ENTRADAS *****************************************
    vr_outras = 0
    vr_ipi = 0
    vr_st = 0
    sqlv = "SELECT * FROM LivSaldoApualufrel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
    Do While Not tblcons2.EOF
    'If tblcons2("CFOP") = "1403" Then  --> para teste
    'A = A
    'End If
    vr_outras = 0
    vr_outras = CDbl(tblcons2("OUTRASENT"))
    sqlv2 = "select sum(icmsst), sum(impostoipi) FROM Liventradaapu where UF = " + AspTip + tblcons2("UF") + AspTip
    sqlv2 = sqlv2 + "AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
    sqlv2 = sqlv2 + "AND DataEntrada BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
    Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
    If IsNull(tblcons3("sum(impostoipi)")) = True Then
        vr_ipi = 0
    Else
        vr_ipi = CDbl(tblcons3("sum(impostoipi)"))
    End If
    If IsNull(tblcons3("sum(icmsst)")) = True Then
        vr_st = 0
    Else
        vr_st = CDbl(tblcons3("sum(icmsst)"))
    End If
    Set tblcons3 = Nothing
    vr_outras = vr_outras + vr_ipi + vr_st
    sqlv3 = "UPDATE LivSaldoApualufrel SET Outrasent = " + MSqlNum(vr_outras)
    sqlv3 = sqlv3 + " WHERE UF = " + AspTip + tblcons2("UF") + AspTip
    sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
    AbreTabela.SqlSELECT (sqlv3)
    vr_ipi = 0
    vr_st = 0
    'Set tblcons3 = Nothing
    tblcons2.MoveNext
    Loop
    Set tblcons2 = Nothing
    '******************************************* SAIDAS ***************************************
    vr_outras = 0
    vr_ipi = 0
    vr_st = 0
    sqlv = "SELECT * FROM LivSaldoApualufrel WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set tblcons2 = AbreTabela.SqlSELECT(sqlv)
    Do While Not tblcons2.EOF 'And tblcons2("CFOP") <> "5405"
    'If tblcons2("CFOP") = "1403" Then  --> para teste
    'A = A
    'End If
    vr_outras = 0
    vr_outras = CDbl(tblcons2("OUTRASSAI"))
    sqlv2 = "select sum(icmsst), sum(impostoipi) FROM LivSaidaapu where UF = " + AspTip + tblcons2("UF") + AspTip
    sqlv2 = sqlv2 + "AND empresa = " + AspTip + tblcons2("Empresa") + AspTip + Chr(13)
    sqlv2 = sqlv2 + "AND Dataemissao BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("data")))
    Set tblcons3 = AbreTabela.SqlSELECT(sqlv2)
    If IsNull(tblcons3("sum(impostoipi)")) = True Then
        vr_ipi = 0
    Else
        vr_ipi = CDbl(tblcons3("sum(impostoipi)"))
    End If
    If IsNull(tblcons3("sum(icmsst)")) = True Then
        vr_st = 0
    Else
        vr_st = CDbl(tblcons3("sum(icmsst)"))
    End If
    Set tblcons3 = Nothing
    vr_outras = vr_outras + vr_ipi + vr_st
    sqlv3 = "UPDATE LivSaldoApualufrel SET OutrasSai = " + MSqlNum(vr_outras)
    sqlv3 = sqlv3 + " WHERE UF = " + AspTip + tblcons2("UF") + AspTip
    sqlv3 = sqlv3 + " AND Empresa = " + AspTip + tblcons2("Empresa") + AspTip
    AbreTabela.SqlSELECT (sqlv3)
    vr_ipi = 0
    vr_st = 0
    'Set tblcons3 = Nothing
    tblcons2.MoveNext
    Loop
    Set tblcons2 = Nothing
End Sub
Sub Filtrar_LivEntradaRel()
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    MascTip = "##/##/####": MascCpo = FormName.TxtDatMin: Mascara: DatMin = MascRetSql
    MascTip = "##/##/####": MascCpo = FormName.TxtDatMax: Mascara: DatMax = MascRetSql
    '******************************************************************************************************************
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM  EstGems," + Chr(13)
    SQL = SQL + "       EstGemsFiscais," + Chr(13)
    SQL = SQL + "       CadFornecedor," + Chr(13)
    SQL = SQL + "       Cep," + Chr(13)
    SQL = SQL + "       CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + " AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", FormName.ListaEmpresaSelecionado, 2, "L", False, "EstGems.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", FormName.ListaEmpresaSelecionado, 2, "L", False, "EstGems.EmpresaEntrada") + Chr(13)
    SQL = SQL + " AND   EstGems.Data BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + " AND   EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND   EstGems.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X' )" + Chr(13)
    SQL = SQL + " AND   EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND   EstGems.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + " )"
    SQL = SQL + " AND   EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo"
    '******************************************************************************************************************
    If FormName.ListaCfopSelecionado.ListCount > 0 Then
        SQL = SQL + PLstSel("A", FormName.ListaCfopSelecionado, 4, "L", False, "EstGemsFiscais.Cfop") + Chr(13)
    End If
    '******************************************************************************************************************
    SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
    SQL = SQL + " ORDER BY EstGems.Data, EstGems.Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        Screen.MousePointer = 0
        MsgBox "Não existe registro para este Filtro", vbExclamation, "Atenção !!!"
        FormName.ListaCfop.SetFocus
        Exit Sub
    End If
    '******************************************************************************************************************
    FormName.Termometro.Visible = True
    FormName.Termometro.Min = 0
    FormName.Termometro.Value = 0
    FormName.Termometro.Max = TblCons(0) + 1
    '******************************************************************************************************************
    SQL = " SELECT EstGems.Registro," + Chr(13)
    SQL = SQL + "       EstGems.Empresa," + Chr(13)
    SQL = SQL + "       EstGems.PautaFiscal," + Chr(13)
    SQL = SQL + "       EstGems.ValorContabil AS ValorContabilGems," + Chr(13)
    SQL = SQL + "       EstGems.BaseIcms," + Chr(13)
    SQL = SQL + "       EstGems.Icms," + Chr(13)
    SQL = SQL + "       EstGems.UsuarioCadastro," + Chr(13)
    SQL = SQL + "       EstGems.RegFiscal," + Chr(13)
    SQL = SQL + "       EstGems.Data," + Chr(13)
    SQL = SQL + "       EstGems.DocumentoData," + Chr(13)
    SQL = SQL + "       EstGems.DocumentoEspecie," + Chr(13)
    SQL = SQL + "       EstGems.Documento," + Chr(13)
    SQL = SQL + "       EstGems.DocumentoSerie," + Chr(13)
    SQL = SQL + "       EstGems.DocumentoEmitente," + Chr(13)
    SQL = SQL + "       Cep.UF AS UF," + Chr(13)
    SQL = SQL + "     NVL(EstGemsFiscais.Aliquota,0)+NVL(EstGemsFiscais.AliquotaSimples,0) AS Aliquota," + Chr(13)
    SQL = SQL + "     NVL(EstGemsFiscais.IcmsBase,0)+NVL(EstGemsFiscais.IcmsBaseSimples,0)+EstGemsFiscais.IcmsIsento+EstGemsFiscais.IcmsOutras+EstGemsFiscais.IcmsSt+EstGemsFiscais.IpiCredito+EstGemsFiscais.SegFrete AS Contabil," + Chr(13)
    SQL = SQL + "     NVL(EstGemsFiscais.IcmsBase,0)+NVL(EstGemsFiscais.IcmsBaseSimples,0) AS IcmsBase," + Chr(13)
    SQL = SQL + "     NVL(EstGemsFiscais.IcmsImposto,0)+NVL(EstGemsFiscais.IcmsImpostoSimples,0) AS IcmsImposto," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.IcmsSt," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.IcmsIsento ," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.IcmsOutras ," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.IpiBase ," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.IpiImposto ," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.IpiIsento ," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.IpiOutras ," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.IpiCredito ," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.TipoMovimento ," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.Decreto ," + Chr(13)
    SQL = SQL + "       EstGemsFiscais.Cfop," + Chr(13)
    SQL = SQL + "       Decode (EstGems.GnreValor,0,' ','X') AS Gnre," + Chr(13)
    SQL = SQL + "       EstGems.GnreData," + Chr(13)
    SQL = SQL + "       EstGems.GnreValor" + Chr(13)
    SQL = SQL + " FROM  EstGems," + Chr(13)
    SQL = SQL + "       EstGemsFiscais," + Chr(13)
    SQL = SQL + "       CadFornecedor," + Chr(13)
    SQL = SQL + "       Cep," + Chr(13)
    SQL = SQL + "       CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + " AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", FormName.ListaEmpresaSelecionado, 2, "L", False, "EstGems.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", FormName.ListaEmpresaSelecionado, 2, "L", False, "EstGems.EmpresaEntrada") + Chr(13)
    SQL = SQL + " AND   EstGems.Data BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + " AND   EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND   EstGems.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X' )" + Chr(13)
    SQL = SQL + " AND   EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND   EstGems.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + " )"
    SQL = SQL + " AND   EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    '******************************************************************************************************************
    If FormName.ListaCfopSelecionado.ListCount > 0 Then
        SQL = SQL + PLstSel("A", FormName.ListaCfopSelecionado, 4, "L", False, "EstGemsFiscais.Cfop") + Chr(13)
    End If
    '******************************************************************************************************************
    SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
   'SQL = SQL + " AND EstGems.Registro = '0100000000785805'" + Chr(13)               '        <<<<------ PARA TESTE DESMARQUE
    SQL = SQL + " ORDER BY EstGems.Data, EstGems.Registro"
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '******************************************************************************************************************
    TblConsEstgems.MoveFirst
    '******************************************************************************************************************
    While Not (TblConsEstgems.EOF)
        '**************************************************************************************************************
        FormName.Termometro.Value = FormName.Termometro.Value + 1
        DoEvents
        '**************************************************************************************************************
        FormName.Caption = "Analisando GEMS : " + TblConsEstgems("Registro") + " ..."
        SQL = "INSERT INTO LivEntradaTmp (" + Chr(13)
        SQL = SQL + " Registro, " + Chr(13)
        SQL = SQL + " Empresa, " + Chr(13)
        SQL = SQL + " Usuario, " + Chr(13)
        SQL = SQL + " RegFiscal, " + Chr(13)
        SQL = SQL + " DataEntrada, " + Chr(13)
        SQL = SQL + " DataEmissao, " + Chr(13)
        SQL = SQL + " Especie, " + Chr(13)
        SQL = SQL + " Numeracao, " + Chr(13)
        SQL = SQL + " Serie, " + Chr(13)
        SQL = SQL + " Fornecedor, " + Chr(13)
        SQL = SQL + " TipoMovimento, " + Chr(13)
        SQL = SQL + " Decreto, " + Chr(13)
        SQL = SQL + " Gnre, " + Chr(13)
        SQL = SQL + " GnreData, " + Chr(13)
        SQL = SQL + " GnreValor, " + Chr(13)
        SQL = SQL + " NaturezaDip, " + Chr(13)
        SQL = SQL + " Cfop, " + Chr(13)
        SQL = SQL + " Ciopi, " + Chr(13)
        SQL = SQL + " Referencia, " + Chr(13)
        SQL = SQL + " UF, " + Chr(13)
        SQL = SQL + " ValorContabil, " + Chr(13)
        SQL = SQL + " PautaFiscal, " + Chr(13)
        SQL = SQL + " IcmsOperacao, " + Chr(13)
        SQL = SQL + " IcmsOperacao1, " + Chr(13)
        SQL = SQL + " IcmsOperacao2, " + Chr(13)
        SQL = SQL + " IcmsOperacao3, " + Chr(13)
        SQL = SQL + " TipoTributacaoIcms, " + Chr(13)
        SQL = SQL + " BaseCalculoIcms, " + Chr(13)
        SQL = SQL + " AliquotaIcms, " + Chr(13)
        SQL = SQL + " ImpostoIcms, " + Chr(13)
        SQL = SQL + " IsentasIcms, " + Chr(13)
        SQL = SQL + " OutrasIcms, " + Chr(13)
        SQL = SQL + " IcmsST, " + Chr(13)
        SQL = SQL + " Complemento, " + Chr(13)
        SQL = SQL + " IpiOperacao, " + Chr(13)
        SQL = SQL + " IpiOperacao1, " + Chr(13)
        SQL = SQL + " IpiOperacao2, " + Chr(13)
        SQL = SQL + " IpiOperacao3, " + Chr(13)
        SQL = SQL + " TipoTributacaoIpi, " + Chr(13)
        SQL = SQL + " BaseCalculoIpi, " + Chr(13)
        SQL = SQL + " AliquotaIpi, " + Chr(13)
        SQL = SQL + " ImpostoIpi, " + Chr(13)
        SQL = SQL + " IsentasIpi, " + Chr(13)
        SQL = SQL + " OutrasIpi, " + Chr(13)
        SQL = SQL + " Observacao) " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TblConsEstgems("Registro")) + ", " + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
        SQL = SQL + MSqlStr(MNull(TblConsEstgems("UsuarioCadastro"))) + ", " + Chr(13)         'Usuario
        SQL = SQL + MSqlStr(TblConsEstgems("RegFiscal")) + ", " + Chr(13)                      'RegFiscal
        MascTip = "##/##/####": MascCpo = TblConsEstgems("Data"): Mascara
        SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEntrada
        MascTip = "##/##/####": MascCpo = TblConsEstgems("DocumentoData"): Mascara
        SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEmissao
        SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEspecie")) + ", " + Chr(13)               'Especie
        SQL = SQL + MSqlStr(TblConsEstgems("Documento")) + ", " + Chr(13)                      'Numeracao
        If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
            SQL = SQL + MSqlStr(TblConsEstgems("DocumentoSerie")) + ", " + Chr(13)             'Serie
        Else
            SQL = SQL + MSqlStr("") + ", " + Chr(13)                                           'Serie
        End If
        SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEmitente")) + ", " + Chr(13)              'Fornecedor
        SQL = SQL + MSqlStr(TblConsEstgems("TipoMovimento")) + ", " + Chr(13)                  'TipoMovimento
        SQL = SQL + MSqlStr(TblConsEstgems("Decreto")) + ", " + Chr(13)                        'Decreto
        SQL = SQL + MSqlStr(MNull(TblConsEstgems("Gnre"))) + ", " + Chr(13)                    'Gnre
        SQL = SQL + MSqlDat(MNull(TblConsEstgems("GnreData"))) + ", " + Chr(13)                'GnreData
        SQL = SQL + MSqlNum(MNull(TblConsEstgems("GnreValor"))) + ", " + Chr(13)               'GnreValor
        SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
        SQL = SQL + MSqlStr(TblConsEstgems("Cfop")) + ", " + Chr(13)                           'Cfop
        SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
        SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
        SQL = SQL + MSqlStr(TblConsEstgems("UF")) + ", " + Chr(13)                             'UF
        '**************************************************************************************************************
        If TblConsEstgems("PautaFiscal") <> 0 And TblConsEstgems("BaseIcms") <> 0 Then
            Pauta = TblConsEstgems("PautaFiscal") - TblConsEstgems("BaseIcms")
        Else
            Pauta = 0
        End If
        SQL = SQL + MSqlNum(TblConsEstgems("Contabil") - Pauta) + ", " + Chr(13)               'ValorContabil
        '**************************************************************************************************************
        SQL = SQL + MSqlNum(TblConsEstgems("PautaFiscal")) + ", " + Chr(13)                    'PautaFiscal
        '**************************************************************************************************************
        TotOperacao = TblConsEstgems("IcmsBase") + TblConsEstgems("IcmsOutras") + TblConsEstgems("IcmsIsento")
        SQL = SQL + MSqlNum(TotOperacao) + ", " + Chr(13)                                      'IcmsOperacao
        If MVal(TblConsEstgems("IcmsOutras")) <> 0 Or TotOperacao = 0 Then
            Tip = "3"
        End If
        If MVal(TblConsEstgems("IcmsIsento")) <> 0 Then
            Tip = "2"
        End If
        If MVal(TblConsEstgems("IcmsBase")) <> 0 Then
            Tip = "1"
        End If
        SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + ", " + Chr(13)               'IcmsOperacao1
        SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + ", " + Chr(13)                     'IcmsOperacao2
        SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + ", " + Chr(13)                     'IcmsOperacao3
        SQL = SQL + MSqlStr(Tip) + ", " + Chr(13)                                              'TipoTributacaoIcms
        SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + ", " + Chr(13)               'BaseCalculoIcms
        SQL = SQL + MSqlNum(TblConsEstgems("Aliquota")) + ", " + Chr(13)                       'AliquotaIcms
        Imposto = MVal(TblConsEstgems("IcmsImposto"))
        If Right(TblConsEstgems("Cfop"), 3) = "604" Then Imposto = TblConsEstgems("Icms")
        If TblConsEstgems("Icms") <> 0 And TblConsEstgems("Contabil") = 0 Then Imposto = TblConsEstgems("Icms")
        SQL = SQL + MSqlNum(Imposto) + ", " + Chr(13)                                          'ImpostoIcms
        SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + ", " + Chr(13)                     'IsentasIcms
        SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + ", " + Chr(13)                     'OutrasIcms
        SQL = SQL + MSqlNum(TblConsEstgems("IcmsSt")) + ", " + Chr(13)                         'IcmsST
        COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsEstgems("IcmsOutras"))
        SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                      'Complemento
        TotOperacao = TblConsEstgems("IpiBase") + TblConsEstgems("IpiOutras") + TblConsEstgems("IpiIsento")
        SQL = SQL + MSqlNum(TotOperacao) + ", " + Chr(13)                                      'IpiOperacao
        If MVal(TblConsEstgems("IpiOutras")) <> 0 Or TotOperacao = 0 Then
            Tip = "3"
        End If
        If MVal(TblConsEstgems("IpiIsento")) <> 0 Then
            Tip = "2"
        End If
        If MVal(TblConsEstgems("IpiBase")) <> 0 Then
            Tip = "1"
        End If
        SQL = SQL + MSqlNum(TblConsEstgems("IpiBase")) + ", " + Chr(13)                        'IpiOperacao1
        SQL = SQL + MSqlNum(TblConsEstgems("IpiIsento")) + ", " + Chr(13)                      'IpiOperacao2
        SQL = SQL + MSqlNum(TblConsEstgems("IpiOutras")) + ", " + Chr(13)                      'IpiOperacao3
        SQL = SQL + MSqlStr(Tip) + ", " + Chr(13)                                              'TipoTributacaoIpi
        SQL = SQL + MSqlNum(TblConsEstgems("IpiBase")) + ", " + Chr(13)                        'BaseCalculoIpi
        If TblConsEstgems("IpiBase") <> 0 Then
            AliquotaIpi = TblConsEstgems("IpiCredito") / TblConsEstgems("IpiBase") * 100
        Else
            AliquotaIpi = 0
        End If
        SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                      'AliquotaIpi
        If IntegracaoTerceiros = True Then
            SQL = SQL + MSqlNum(TblConsEstgems("IpiCredito")) + ", " + Chr(13)                  'ImpostoIpi
        Else
            SQL = SQL + MSqlNum(TblConsEstgems("IpiImposto")) + ", " + Chr(13)                  'ImpostoIpi
        End If
        SQL = SQL + MSqlNum(TblConsEstgems("IpiIsento")) + ", " + Chr(13)                      'IsentasIpi
        SQL = SQL + MSqlNum(TblConsEstgems("IpiOutras")) + ", " + Chr(13)                      'OutrasIpi
        SQL = SQL + MSqlStr(" ") + ") "                                                        'Observacao
        AbreTabela.SqlSELECT (SQL)
        TblConsEstgems.MoveNext
    Wend
    FormName.Termometro.Value = FormName.Termometro.Max
    Set TblConsEstgems = Nothing
    '******************************************************************************************************************
    FormName.Caption = Titulo
    '******************************************************************************************************************
    FormName.Termometro.Visible = False
    Screen.MousePointer = 0
End Sub
Sub Criar_LivSaidaRel()
    FormName.Caption = "CRIANDO " + "T" + UsuarioCodigo + "_LIVSAIDAREL"
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    '********************************************* CFOP **************************************************************************
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroCfopTmp"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroCfopTmp" + Chr(13)
    SQL = SQL + " (Cfop   VARCHAR2(4))"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    For A = 0 To FormName.ListaCfopSelecionado.ListCount - 1
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_FiltroCfopTmp SELECT " + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4)) + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cfop ON " + "T" + UsuarioCodigo + "_FiltroCfopTmp (Cfop) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    '********************************************* TIPOMOVIMENTO *****************************************************************
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp" + Chr(13)
    SQL = SQL + " (TipoMovimento   VARCHAR2(3))"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    For A = 0 To FormName.ListaTipoMovimentoSelecionado.ListCount - 1
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp SELECT " + MSqlStr(Left(FormName.ListaTipoMovimentoSelecionado.List(A), 3)) + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_TipoMovimento ON " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp (TipoMovimento) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    '********************************************* DECRETO ***********************************************************************
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroDecretoTmp"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroDecretoTmp" + Chr(13)
    SQL = SQL + " (Decreto   VARCHAR2(4))"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    For A = 0 To FormName.ListaDecretoSelecionado.ListCount - 1
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_FiltroDecretoTmp SELECT " + MSqlStr(Left(FormName.ListaDecretoSelecionado.List(A), 4)) + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Decreto ON " + "T" + UsuarioCodigo + "_FiltroDecretoTmp (Decreto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    '********************************************* DESTINATARIO ******************************************************************
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroDestinatarioTmp"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroDestinatarioTmp" + Chr(13)
    SQL = SQL + " (Destinatario   VARCHAR2(7))"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    For A = 0 To FormName.ListaDestinatarioSelecionado.ListCount - 1
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_FiltroDestinatarioTmp SELECT " + MSqlStr(Right(FormName.ListaDestinatarioSelecionado.List(A), 7)) + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Destinatario ON " + "T" + UsuarioCodigo + "_FiltroDestinatarioTmp (Destinatario) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSaidaRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_LivSaidaRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivSaidaTmp" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LivSaidaTmp.Cfop IN (SELECT Cfop FROM " + "T" + UsuarioCodigo + "_FiltroCfopTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LivSaidaTmp.TipoMovimento IN (SELECT TipoMovimento FROM " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LivSaidaTmp.Decreto IN (SELECT Decreto FROM " + "T" + UsuarioCodigo + "_FiltroDecretoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LivSaidaTmp.Destinatario IN (SELECT Destinatario FROM " + "T" + UsuarioCodigo + "_FiltroDestinatarioTmp)"
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
End Sub
Sub Filtrar_LivSaidaRel(Optional ByVal VendasExclusivaEcf As Boolean = False)
    ' NÃO USA MAIS
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    MascTip = "##/##/####": MascCpo = FormName.TxtDatMin: Mascara: DatMin = MascRetSql
    MascTip = "##/##/####": MascCpo = FormName.TxtDatMax: Mascara: DatMax = MascRetSql
    '******************************************************************************************************************
    FormName.Caption = "Selecionado VendaPedido ..."
    '******************************************************************************************************************
    If (FormName.OptEcf(0).Value = True Or FormName.OptEcf(2).Value = True) Then
        If VendasExclusivaEcf = True Then
            '**************************************************************************************************************
            'CFOP 5102 E 6102 QUE TRANSFORMARA EM 5929
            '**************************************************************************************************************
            SQL = " SELECT Count(*)  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaPedido," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais," + Chr(13)
            SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
            SQL = SQL + " Cep," + Chr(13)
            SQL = SQL + " CadTipoMovimento " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Empresa IN ("
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + " ) " + Chr(13)
            '**************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " SUBSTR(VendaPedido.Cfop,2,3) IN ("
            SQL = SQL + MSqlStr("102") + ")"
            SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '**********************************************************************************************************
                FormName.Termometro.Visible = True
                FormName.Termometro.Min = 0
                FormName.Termometro.Value = 0
                FormName.Termometro.Max = TblCons(0) + 1
                '**********************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " VendaPedido.Registro," + Chr(13)
                SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
                SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
                SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
                SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
                SQL = SQL + " VendaPedido.Nota," + Chr(13)
                SQL = SQL + " VendaPedido.Serie," + Chr(13)
                SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
                SQL = SQL + " VendaPedido.Cfop," + Chr(13)
                SQL = SQL + " VendaPedido.TipoMovimento AS TipoMovimento," + Chr(13)
                SQL = SQL + " NVL(CadTipoMovimento.Decreto,'0000') AS Decreto," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil AS Contabil " + " ," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsBase," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsImposto," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS Aliquota," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsIsento," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil AS IcmsOutras," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsSt," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiBase," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiImposto," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiCredito," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiIsento, " + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiOutras, " + Chr(13)
                SQL = SQL + " Cep.UF AS UF  " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + " VendaPedido," + Chr(13)
                SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
                SQL = SQL + " Cep," + Chr(13)
                SQL = SQL + " CadTipoMovimento " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
                '**********************************************************************************************************
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.Empresa IN ("
                For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                    If A <> 0 Then
                        SQL = SQL + " , "
                    End If
                    SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
                Next A
                SQL = SQL + " ) " + Chr(13)
                '**********************************************************************************************************
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " SUBSTR(VendaPedido.Cfop,2,3) IN ("
                SQL = SQL + MSqlStr("102") + ")"
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + "  SUBSTR(VendaPedido.Cfop,2,3) <> " + MSqlStr("929")
                SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
                SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
                SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
                Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
                '**********************************************************************************************************
                TblConsVendaPedido.MoveFirst
                '**********************************************************************************************************
                FormName.Caption = "Incluindo no LivSaidaTmp ..."
                '**********************************************************************************************************
                While Not (TblConsVendaPedido.EOF)
                    '******************************************************************************************************
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
                    '******************************************************************************************************
                    SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
                    SQL = SQL + " Registro, " + Chr(13)
                    SQL = SQL + " Empresa, " + Chr(13)
                    SQL = SQL + " Usuario, " + Chr(13)
                    SQL = SQL + " RegFiscal, " + Chr(13)
                    SQL = SQL + " DataEmissao, " + Chr(13)
                    SQL = SQL + " Especie, " + Chr(13)
                    SQL = SQL + " NumeracaoInicial, " + Chr(13)
                    SQL = SQL + " NumeracaoFinal, " + Chr(13)
                    SQL = SQL + " Serie, " + Chr(13)
                    SQL = SQL + " SubSerie, " + Chr(13)
                    SQL = SQL + " Destinatario, " + Chr(13)
                    SQL = SQL + " TipoMovimento, " + Chr(13)
                    SQL = SQL + " Decreto, " + Chr(13)
                    SQL = SQL + " NaturezaDip, " + Chr(13)
                    SQL = SQL + " Cfop, " + Chr(13)
                    SQL = SQL + " Ciopi, " + Chr(13)
                    SQL = SQL + " Referencia, " + Chr(13)
                    SQL = SQL + " UF, " + Chr(13)
                    SQL = SQL + " ValorContabil, " + Chr(13)
                    SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                    SQL = SQL + " AliquotaIcms, " + Chr(13)
                    SQL = SQL + " ImpostoIcms, " + Chr(13)
                    SQL = SQL + " IsentasIcms, " + Chr(13)
                    SQL = SQL + " OutrasIcms, " + Chr(13)
                    SQL = SQL + " IcmsST, " + Chr(13)
                    SQL = SQL + " Complemento, " + Chr(13)
                    SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                    SQL = SQL + " AliquotaIpi, " + Chr(13)
                    SQL = SQL + " ImpostoIpi, " + Chr(13)
                    SQL = SQL + " IsentasIpi, " + Chr(13)
                    SQL = SQL + " OutrasIpi, " + Chr(13)
                    SQL = SQL + " Observacao) " + Chr(13)
                    SQL = SQL + " VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                   'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)         'RegFiscal
                    MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                    SQL = SQL + MascRetSql + ", " + Chr(13)                                                         'DataEmissao
                    If TblConsVendaPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                          'Especie
                    Else
                        SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                          'Especie
                    End If
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                    If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                        If TblConsVendaPedido("Serie") <> "CT" Then
                            SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)               'Serie
                        Else
                            SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                      'Serie
                        End If
                    Else
                        SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                    End If
                    SQL = SQL + MSqlStr("   ") + ", " + Chr(13)                                             'SubSerie
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
                        SQL = SQL + MSqlStr(Left(TblConsVendaPedido("Cfop"), 1) + "929") + ", " + Chr(13)   'Cfop
                    Else
                        SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                    'Cfop
                    End If
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)             'ValorContabil
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)             'BaseCalculoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)             'AliquotaIcms
                    SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + ", " + Chr(13)   'ImpostoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)           'IsentasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)           'OutrasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)               'IcmsST
                    COMPLEMENTO = 0
                    If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                    SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                               'Complemento
                    '**********************************************************************************************************
                    If TipoEmpresa = "I" Then
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)          'BaseCalculoIpi
                        If TblConsVendaPedido("IpiBase") <> 0 Then
                            AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                        Else
                            AliquotaIpi = 0
                        End If
                        SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                           'AliquotaIpi
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + ", " + Chr(13)       'ImpostoIpi
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)        'IsentasIpi
                        SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)        'OutrasIpi
                    Else
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                          'BaseCalculoIpi
                        AliquotaIpi = 0
                        SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                           'AliquotaIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                   'ImpostoIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                   'IsentasIpi
                        SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                   'OutrasIpi
                    End If
                    '**********************************************************************************************************
                    If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                        SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                         'Observacao
                    Else
                        SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                             'Observacao
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVendaPedido.MoveNext
                Wend
                Set TblConsVendaPedido = Nothing
                FormName.Termometro.Value = FormName.Termometro.Max
            End If
        End If
        '**************************************************************************************************************
        'CFOP DIFERENTES DE 5102 E 6102
        '**************************************************************************************************************
        SQL = " SELECT Count(*)  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " VendaPedido," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais," + Chr(13)
        SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
        SQL = SQL + " Cep," + Chr(13)
        SQL = SQL + " CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        '**************************************************************************************************************
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedido.Empresa IN ("
        For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
            If A <> 0 Then
                SQL = SQL + " , "
            End If
            SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
        Next A
        SQL = SQL + " ) " + Chr(13)
        '**************************************************************************************************************
        If FormName.ListaCfopSelecionado.ListCount > 0 Then
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop IN ("
            For A = 0 To FormName.ListaCfopSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4))
            Next A
            SQL = SQL + " ) " + Chr(13)
        End If
        '**************************************************************************************************************
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(VendaPedido.Cfop,2,3) NOT IN ("
        If VendasExclusivaEcf = True Then
            SQL = SQL + MSqlStr("102") + ","
        End If
        SQL = SQL + MSqlStr("929") + ")" + Chr(13)
        SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
        SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
            '**********************************************************************************************************
            FormName.Termometro.Visible = True
            FormName.Termometro.Min = 0
            FormName.Termometro.Value = 0
            FormName.Termometro.Max = TblCons(0) + 1
            '**********************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " VendaPedido.Registro," + Chr(13)
            SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
            SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
            SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
            SQL = SQL + " VendaPedido.Nota," + Chr(13)
            SQL = SQL + " VendaPedido.Serie," + Chr(13)
            SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
            SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.TipoMovimento," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Decreto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito AS Contabil " + " ," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsBase," + Chr(13)
            '------------------------------------------------------
            '          DECODE PARA COMPLEMENTO DE ICMS
            '------------------------------------------------------
            SQL = SQL + " DECODE(VendaPedido.ValorContabil, 0, VendaPedido.Icms, VendaPedidoFiscais.IcmsImposto) As IcmsImposto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Aliquota," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsIsento," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsOutras," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsSt," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiBase," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiImposto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiCredito," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiIsento, " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiOutras, " + Chr(13)
            SQL = SQL + " Cep.UF AS UF  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaPedido," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais," + Chr(13)
            SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
            SQL = SQL + " Cep," + Chr(13)
            SQL = SQL + " CadTipoMovimento " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
            '**********************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Empresa IN ("
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + " ) " + Chr(13)
            '**********************************************************************************************************
            If FormName.ListaCfopSelecionado.ListCount > 0 Then
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " VendaPedidoFiscais.Cfop IN ("
                For A = 0 To FormName.ListaCfopSelecionado.ListCount - 1
                    If A <> 0 Then
                        SQL = SQL + " , "
                    End If
                    SQL = SQL + MSqlStr(Left(FormName.ListaCfopSelecionado.List(A), 4))
                Next A
                SQL = SQL + " ) " + Chr(13)
            End If
            '**********************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " SUBSTR(VendaPedido.Cfop,2,3) NOT IN ("
            If VendasExclusivaEcf = True Then
                SQL = SQL + MSqlStr("102") + ","
            End If
            SQL = SQL + MSqlStr("929") + ")" + Chr(13)
            SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + " AND CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
            Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
            '**********************************************************************************************************
            If Not (TblConsVendaPedido.EOF) Then
                TblConsVendaPedido.MoveFirst
                '**********************************************************************************************************
                While Not (TblConsVendaPedido.EOF)
                    '******************************************************************************************************
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
                    '******************************************************************************************************
                    SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
                    SQL = SQL + " Registro, " + Chr(13)
                    SQL = SQL + " Empresa, " + Chr(13)
                    SQL = SQL + " Usuario, " + Chr(13)
                    SQL = SQL + " RegFiscal, " + Chr(13)
                    SQL = SQL + " DataEmissao, " + Chr(13)
                    SQL = SQL + " Especie, " + Chr(13)
                    SQL = SQL + " NumeracaoInicial, " + Chr(13)
                    SQL = SQL + " NumeracaoFinal, " + Chr(13)
                    SQL = SQL + " Serie, " + Chr(13)
                    SQL = SQL + " SubSerie, " + Chr(13)
                    SQL = SQL + " Destinatario, " + Chr(13)
                    SQL = SQL + " TipoMovimento, " + Chr(13)
                    SQL = SQL + " Decreto, " + Chr(13)
                    SQL = SQL + " NaturezaDip, " + Chr(13)
                    SQL = SQL + " Cfop, " + Chr(13)
                    SQL = SQL + " Ciopi, " + Chr(13)
                    SQL = SQL + " Referencia, " + Chr(13)
                    SQL = SQL + " UF, " + Chr(13)
                    SQL = SQL + " ValorContabil, " + Chr(13)
                    SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                    SQL = SQL + " AliquotaIcms, " + Chr(13)
                    SQL = SQL + " ImpostoIcms, " + Chr(13)
                    SQL = SQL + " IsentasIcms, " + Chr(13)
                    SQL = SQL + " OutrasIcms, " + Chr(13)
                    SQL = SQL + " IcmsST, " + Chr(13)
                    SQL = SQL + " Complemento, " + Chr(13)
                    SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                    SQL = SQL + " AliquotaIpi, " + Chr(13)
                    SQL = SQL + " ImpostoIpi, " + Chr(13)
                    SQL = SQL + " IsentasIpi, " + Chr(13)
                    SQL = SQL + " OutrasIpi, " + Chr(13)
                    SQL = SQL + " Observacao) " + Chr(13)
                    SQL = SQL + " VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                                 'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                          'Empresa
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)                          'Usuario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                                'RegFiscal
                    MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                    SQL = SQL + MascRetSql + ", " + Chr(13)                                                              'DataEmissao
                    If TblConsVendaPedido("Serie") <> "CT" Then
                        SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                                        'Especie
                    Else
                        SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                                        'Especie
                    End If
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                                     'NumeracaoInicial
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                                     'NumeracaoFinal
                    If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                        If TblConsVendaPedido("Serie") <> "CT" Then
                            SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)                             'Serie
                        Else
                            SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                                    'Serie
                        End If
                    Else
                        SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                                        'Serie
                    End If
                    SQL = SQL + MSqlStr("   ") + ", " + Chr(13)                                                          'SubSerie
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)                             'Destinatario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)                            'TipoMovimento
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                                  'Decreto
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'NaturezaDip
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                                      'Cfop
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'Ciopi
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                           'Referencia
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                                       'UF
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                                 'ValorContabil
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)                                 'BaseCalculoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)                                 'AliquotaIcms
                    SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + ", " + Chr(13)       'ImpostoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)                               'IsentasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)                               'OutrasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)                                   'IcmsST
                    COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                    SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                                    'Complemento
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)                                  'BaseCalculoIpi
                    If TblConsVendaPedido("IpiBase") <> 0 Then
                        AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                    Else
                        AliquotaIpi = 0
                    End If
                    SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                                    'AliquotaIpi
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + ", " + Chr(13)                               'ImpostoIpi
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)                                'IsentasIpi
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)                                'OutrasIpi
                    If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                        SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                                     'Observacao
                    Else
                        SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                                         'Observacao
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVendaPedido.MoveNext
                Wend
            End If
            Set TblConsVendaPedido = Nothing
            FormName.Termometro.Value = FormName.Termometro.Max
        End If
    End If
    If FormName.OptEcf(1).Value = True Or FormName.OptEcf(2).Value = True Then
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            '********************************************************************************
            '   ECFS
            '********************************************************************************
            SQL = "SELECT  Cnpj,Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CnpjEmp = TblCons("Cnpj")
            SQL = "SELECT  UF FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
            Set TblConsCep = AbreTabela.SqlSELECT(SQL)
            UF = TblConsCep("UF")
            Set TblConsCep = Nothing
            '*********************************************************
            SQL = "SELECT Codigo FROM " + TabelaDestinatario + " WHERE CnpjCpf = " + MSqlStr(CnpjEmp)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Destinatario = TblCons("Codigo")
            Set TblCons = Nothing
            '*******************************************************
            SQL = " SELECT Count(*)  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcf " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " GerencialOk IS NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Empresa IN ("
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + " ) " + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Data BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcfFiscais)"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '*******************************************************
                FormName.Termometro.Visible = True
                FormName.Termometro.Min = 0
                FormName.Termometro.Value = 0
                FormName.Termometro.Max = TblCons(0) + 1
                '*******************************************************
                SQL = " SELECT *  " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + " VendaEcf " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " CanceladoOk IS NULL" + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " GerencialOk IS NULL" + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Empresa IN ("
                For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                    If A <> 0 Then
                        SQL = SQL + " , "
                    End If
                    SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
                Next A
                SQL = SQL + " ) " + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Data BETWEEN " + DatMin + " AND " + DatMax
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcfFiscais)"
                SQL = SQL + " ORDER BY Data, Registro " + Chr(13)
                Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
                '*******************************************************
                TblConsVendaEcf.MoveFirst
                '*******************************************************
                While Not (TblConsVendaEcf.EOF)
                    '*******************************************************
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
                    '*******************************************************
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " Aliquota , " + Chr(13)
                    SQL = SQL + " IcmsBase + IcmsIsento + IcmsOutras  + IpiCredito AS Contabil " + " ," + Chr(13)
                    SQL = SQL + " IcmsBase , " + Chr(13)
                    SQL = SQL + " IcmsImposto , " + Chr(13)
                    SQL = SQL + " IcmsSt , " + Chr(13)
                    SQL = SQL + " IcmsIsento , " + Chr(13)
                    SQL = SQL + " IcmsOutras , " + Chr(13)
                    SQL = SQL + " IpiBase , " + Chr(13)
                    SQL = SQL + " IpiImposto , " + Chr(13)
                    SQL = SQL + " IpiIsento , " + Chr(13)
                    SQL = SQL + " IpiOutras , " + Chr(13)
                    SQL = SQL + " IpiCredito , " + Chr(13)
                    SQL = SQL + " TipoMovimento , " + Chr(13)
                    SQL = SQL + " Decreto , " + Chr(13)
                    SQL = SQL + " Cfop   " + Chr(13)
                    SQL = SQL + " FROM " + Chr(13)
                    SQL = SQL + " VendaEcfFiscais " + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " Registro = " + MSqlStr(TblConsVendaEcf("Registro")) + Chr(13)
                    Set TblConsVendaEcfFiscais = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsVendaEcfFiscais.EOF) Then
                        TblConsVendaEcfFiscais.MoveFirst
                        While Not (TblConsVendaEcfFiscais.EOF)
                            If Val(TblConsVendaEcfFiscais("Cfop")) >= 5000 Then
                                '*******************************************************
                                SQL = " SELECT Cfop ,LivrosIcms , LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento"))
                                Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                                Ok = True
                                If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                                If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                                    If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                                End If
                                If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                                '*******************************************************
                                If Ok = True Then
                                    SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
                                    SQL = SQL + " Registro, " + Chr(13)
                                    SQL = SQL + " Empresa, " + Chr(13)
                                    SQL = SQL + " Usuario, " + Chr(13)
                                    SQL = SQL + " RegFiscal, " + Chr(13)
                                    SQL = SQL + " DataEmissao, " + Chr(13)
                                    SQL = SQL + " Especie, " + Chr(13)
                                    SQL = SQL + " NumeracaoInicial, " + Chr(13)
                                    SQL = SQL + " NumeracaoFinal, " + Chr(13)
                                    SQL = SQL + " Serie, " + Chr(13)
                                    SQL = SQL + " SubSerie, " + Chr(13)
                                    SQL = SQL + " Destinatario, " + Chr(13)
                                    SQL = SQL + " TipoMovimento, " + Chr(13)
                                    SQL = SQL + " Decreto, " + Chr(13)
                                    SQL = SQL + " NaturezaDip, " + Chr(13)
                                    SQL = SQL + " Cfop, " + Chr(13)
                                    SQL = SQL + " Ciopi, " + Chr(13)
                                    SQL = SQL + " Referencia, " + Chr(13)
                                    SQL = SQL + " UF, " + Chr(13)
                                    SQL = SQL + " ValorContabil, " + Chr(13)
                                    SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                                    SQL = SQL + " AliquotaIcms, " + Chr(13)
                                    SQL = SQL + " ImpostoIcms, " + Chr(13)
                                    SQL = SQL + " IsentasIcms, " + Chr(13)
                                    SQL = SQL + " OutrasIcms, " + Chr(13)
                                    SQL = SQL + " IcmsST, " + Chr(13)
                                    SQL = SQL + " Complemento, " + Chr(13)
                                    SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                                    SQL = SQL + " AliquotaIpi, " + Chr(13)
                                    SQL = SQL + " ImpostoIpi, " + Chr(13)
                                    SQL = SQL + " IsentasIpi, " + Chr(13)
                                    SQL = SQL + " OutrasIpi, " + Chr(13)
                                    SQL = SQL + " Observacao) " + Chr(13)
                                    SQL = SQL + " VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Registro")) + ", " + Chr(13)                   'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                  'Empresa
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("UsuarioCadastro")) + ", " + Chr(13)             'Usuario
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("RegFiscal")) + ", " + Chr(13)              'RegFiscal
                                    MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                                    SQL = SQL + MascRetSql + ", " + Chr(13)                                                      'DataEmissao
                                    SQL = SQL + MSqlStr("MR") + ", " + Chr(13)                                          'Especie
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Inicial")) + ", " + Chr(13)                     'NumeracaoInicial
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Final")) + ", " + Chr(13)                       'NumeracaoFinal
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                         'Serie
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                         'SubSerie
                                    SQL = SQL + MSqlStr(Destinatario) + ", " + Chr(13)                                    'Destinatario
                                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento")) + ", " + Chr(13)        'TipoMovimento
                                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Decreto")) + ", " + Chr(13)              'Decreto
                                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'NaturezaDip
                                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Cfop")) + ", " + Chr(13)                 'Cfop
                                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'Ciopi
                                    Ref = ""
                                    SQL = SQL + MSqlStr(Ref) + ", " + Chr(13)                                             'Referencia
                                    SQL = SQL + MSqlStr(UF) + ", " + Chr(13)                                              'UF
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)         'ValorContabil
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)         'BaseCalculoIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + ", " + Chr(13)         'AliquotaIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsImposto")) + ", " + Chr(13)      'ImpostoIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + ", " + Chr(13)       'IsentasIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + ", " + Chr(13)       'OutrasIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + ", " + Chr(13)           'IcmsST
                                    COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'Complemento
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'BaseCalculoIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'AliquotaIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'ImpostoIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'IsentasIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'OutrasIpi
                                    SQL = SQL + MSqlStr(" ") + ") "                                                       'Observacao
                                    AbreTabela.SqlSELECT (SQL)
                                End If
                            End If
                            TblConsVendaEcfFiscais.MoveNext
                        Wend
                    End If
                    Set TblConsVendaEcfFiscais = Nothing
                    TblConsVendaEcf.MoveNext
                Wend
                FormName.Termometro.Value = FormName.Termometro.Max
                Set TblConsVendaEcf = Nothing
            End If
        Else
            '**************************************************************************************************************
            'ECFS
            '**************************************************************************************************************
            SQL = "SELECT  Cnpj,Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CnpjEmp = TblCons("Cnpj")
            SQL = "SELECT  UF FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
            Set TblConsCep = AbreTabela.SqlSELECT(SQL)
            UF = TblConsCep("UF")
            Set TblConsCep = Nothing
            '**************************************************************************************************************
            SQL = "SELECT Codigo FROM " + TabelaDestinatario + " WHERE CnpjCpf = " + MSqlStr(CnpjEmp)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Destinatario = TblCons("Codigo")
            Set TblCons = Nothing
            '**************************************************************************************************************
            On Error Resume Next
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr"
            AbreTabela.SqlSELECT (SQL)
            On Error GoTo 0
            '**************************************************************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
            SQL = SQL + " AS " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " " + MSqlStr("00000000") + " AS Registro ," + Chr(13)
            SQL = SQL + " " + MSqlStr("000000") + " AS Inicial ," + Chr(13)
            SQL = SQL + " " + MSqlStr("999999") + " AS Final ," + Chr(13)
            SQL = SQL + " VendaEcf.Ecf AS Ecf ," + Chr(13)
            SQL = SQL + " VendaEcf.Data AS Data ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Aliquota AS Aliquota," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.TipoMovimento AS TipoMovimento ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Cfop AS Cfop," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Decreto AS Decreto ,  " + Chr(13)
            SQL = SQL + " SUM(IcmsBase + IcmsIsento + IcmsOutras  + IpiCredito) AS Contabil " + " ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsBase) AS IcmsBase ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsST) AS IcmsST ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsIsento) AS IcmsIsento ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsOutras) AS IcmsOutras ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiBase) AS IpiBase ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiIsento) AS IpiIsento ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiOutras) AS IpiOutras ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiCredito) AS IpiCredito ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsImposto) AS IcmsImposto ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiImposto) AS IpiImposto  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcf , " + Chr(13)
            SQL = SQL + " VendaEcfFiscais   " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " VendaEcf.CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcf.GerencialOk IS NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcf.Registro = VendaEcfFiscais.Registro" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Registro IN ("
            SQL = SQL + "                              SELECT Registro  " + Chr(13)
            SQL = SQL + "                              FROM " + Chr(13)
            SQL = SQL + "                              VendaEcf " + Chr(13)
            SQL = SQL + "                              WHERE " + Chr(13)
            SQL = SQL + "                              Empresa IN ("
            For A = 0 To FormName.ListaEmpresaSelecionado.ListCount - 1
                If A <> 0 Then
                    SQL = SQL + " , "
                End If
                SQL = SQL + MSqlStr(Left(FormName.ListaEmpresaSelecionado.List(A), 2))
            Next A
            SQL = SQL + "                                         ) " + Chr(13)
            SQL = SQL + "                              AND " + Chr(13)
            SQL = SQL + "                              Data BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + "                              )"
            SQL = SQL + " GROUP BY  " + Chr(13)
            SQL = SQL + " VendaEcf.Ecf ," + Chr(13)
            SQL = SQL + " VendaEcf.Data ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Aliquota ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.TipoMovimento ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Cfop  ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Decreto   " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '**************************************************************************************************************
            SQL = " SELECT ROWID ,Ecf , Data  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '**************************************************************************************************************
            FormName.Termometro.Visible = False
            '**************************************************************************************************************
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                '**************************************************************************************************************
                While Not (TblCons.EOF)
                    FormName.Caption = "Agrupando Ecf : " + TblCons("Ecf") + "        " + CStr(TblCons("Data")) + " ..."
                    RowId = TblCons("RowId")
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara: DataSql = MascRetSql
                    '**********************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
                    SQL = SQL + " Registro = (" + Chr(13)
                    SQL = SQL + "            SELECT MIN(Registro) " + Chr(13)
                    SQL = SQL + "            FROM " + Chr(13)
                    SQL = SQL + "            VendaEcf" + Chr(13)
                    SQL = SQL + "            WHERE " + Chr(13)
                    SQL = SQL + "            Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Data = " + DataSql
                    SQL = SQL + "            )" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = ROWIDTOCHAR(" + MSqlStr(RowId) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '**********************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
                    SQL = SQL + " Inicial = (" + Chr(13)
                    SQL = SQL + "            SELECT MIN(Inicial)" + Chr(13)
                    SQL = SQL + "            FROM " + Chr(13)
                    SQL = SQL + "            VendaEcf" + Chr(13)
                    SQL = SQL + "            WHERE " + Chr(13)
                    SQL = SQL + "            CanceladoOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Data = " + DataSql
                    SQL = SQL + "            )" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = ROWIDTOCHAR(" + MSqlStr(RowId) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '**********************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
                    SQL = SQL + " Final = (" + Chr(13)
                    SQL = SQL + "            SELECT MAX(Final)" + Chr(13)
                    SQL = SQL + "            FROM " + Chr(13)
                    SQL = SQL + "            VendaEcf" + Chr(13)
                    SQL = SQL + "            WHERE " + Chr(13)
                    SQL = SQL + "            CanceladoOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Data = " + DataSql
                    SQL = SQL + "            )" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = ROWIDTOCHAR(" + MSqlStr(RowId) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '**********************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '**************************************************************************************************************
            SQL = " SELECT Count(*)  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '**********************************************************************************************************
                FormName.Termometro.Visible = True
                FormName.Termometro.Min = 0
                FormName.Termometro.Value = 0
                FormName.Termometro.Max = TblCons(0) + 1
                '**********************************************************************************************************
                SQL = " SELECT *  " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
                SQL = SQL + " ORDER BY Ecf, Data, Aliquota , TipoMovimento" + Chr(13)
                Set TblConsVendaEcfFiscais = AbreTabela.SqlSELECT(SQL)
                '**********************************************************************************************************
                TblConsVendaEcfFiscais.MoveFirst
                '**********************************************************************************************************
                FormName.Caption = "Incluindo Ecfs no LivSaidaTmp ..."
                '**********************************************************************************************************
                While Not (TblConsVendaEcfFiscais.EOF)
                    '******************************************************************************************************
                    FormName.Termometro.Value = FormName.Termometro.Value + 1
                    DoEvents
                    '******************************************************************************************************
                    If Val(TblConsVendaEcfFiscais("Cfop")) >= 5000 Then
                        '**************************************************************************************************
                        SQL = " SELECT Cfop ,LivrosIcms , LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento"))
                        Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                        Ok = True
                        If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                        If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                            If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                        End If
                        If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                        '**************************************************************************************************
                        If Ok = True Then
                            '**********************************************************************************************
                            MascTip = "##/##/####": MascCpo = TblConsVendaEcfFiscais("Data"): Mascara: DataSql = MascRetSql
                            '**********************************************************************************************
                            SQL = " SELECT * " + Chr(13)
                            SQL = SQL + " FROM " + Chr(13)
                            SQL = SQL + " VendaEcf" + Chr(13)
                            SQL = SQL + " WHERE " + Chr(13)
                            SQL = SQL + " Registro = " + MSqlStr(TblConsVendaEcfFiscais("Registro")) + Chr(13)
                            Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
                            '**********************************************************************************************
                            SQL = "INSERT INTO LivSaidaTmp (" + Chr(13)
                            SQL = SQL + " Registro, " + Chr(13)
                            SQL = SQL + " Empresa, " + Chr(13)
                            SQL = SQL + " Usuario, " + Chr(13)
                            SQL = SQL + " RegFiscal, " + Chr(13)
                            SQL = SQL + " DataEmissao, " + Chr(13)
                            SQL = SQL + " Especie, " + Chr(13)
                            SQL = SQL + " NumeracaoInicial, " + Chr(13)
                            SQL = SQL + " NumeracaoFinal, " + Chr(13)
                            SQL = SQL + " Serie, " + Chr(13)
                            SQL = SQL + " SubSerie, " + Chr(13)
                            SQL = SQL + " Destinatario, " + Chr(13)
                            SQL = SQL + " TipoMovimento, " + Chr(13)
                            SQL = SQL + " Decreto, " + Chr(13)
                            SQL = SQL + " NaturezaDip, " + Chr(13)
                            SQL = SQL + " Cfop, " + Chr(13)
                            SQL = SQL + " Ciopi, " + Chr(13)
                            SQL = SQL + " Referencia, " + Chr(13)
                            SQL = SQL + " UF, " + Chr(13)
                            SQL = SQL + " ValorContabil, " + Chr(13)
                            SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                            SQL = SQL + " AliquotaIcms, " + Chr(13)
                            SQL = SQL + " ImpostoIcms, " + Chr(13)
                            SQL = SQL + " IsentasIcms, " + Chr(13)
                            SQL = SQL + " OutrasIcms, " + Chr(13)
                            SQL = SQL + " IcmsST, " + Chr(13)
                            SQL = SQL + " Complemento, " + Chr(13)
                            SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                            SQL = SQL + " AliquotaIpi, " + Chr(13)
                            SQL = SQL + " ImpostoIpi, " + Chr(13)
                            SQL = SQL + " IsentasIpi, " + Chr(13)
                            SQL = SQL + " OutrasIpi, " + Chr(13)
                            SQL = SQL + " Observacao) " + Chr(13)
                            SQL = SQL + " VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Registro")) + ", " + Chr(13)                    'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                         'Empresa
                            SQL = SQL + MSqlStr(TblConsVendaEcf("UsuarioCadastro")) + ", " + Chr(13)                    'Usuario
                            SQL = SQL + MSqlStr(TblConsVendaEcf("RegFiscal")) + ", " + Chr(13)                     'RegFiscal
                            MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                            SQL = SQL + MascRetSql + ", " + Chr(13)                                                             'DataEmissao
                            SQL = SQL + MSqlStr("MR") + ", " + Chr(13)                                                 'Especie
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Inicial")) + ", " + Chr(13)                     'NumeracaoInicial
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Final")) + ", " + Chr(13)                       'NumeracaoFinal
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                                'Serie
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                                'SubSerie
                            SQL = SQL + MSqlStr(Destinatario) + ", " + Chr(13)                                           'Destinatario
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento")) + ", " + Chr(13)               'TipoMovimento
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Decreto")) + ", " + Chr(13)                     'Decreto
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                 'NaturezaDip
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Cfop")) + ", " + Chr(13)                        'Cfop
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                                 'Ciopi
                            Ref = ""
                            SQL = SQL + MSqlStr(Ref) + ", " + Chr(13)                                                    'Referencia
                            SQL = SQL + MSqlStr(UF) + ", " + Chr(13)                                                     'UF
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)                'ValorContabil
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)                'BaseCalculoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + ", " + Chr(13)                'AliquotaIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsImposto")) + ", " + Chr(13)             'ImpostoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + ", " + Chr(13)              'IsentasIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + ", " + Chr(13)              'OutrasIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + ", " + Chr(13)                  'IcmsST
                            COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'Complemento
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'BaseCalculoIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'AliquotaIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'ImpostoIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'IsentasIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                                  'OutrasIpi
                            SQL = SQL + MSqlStr(" ") + ") "                                                              'Observacao
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    TblConsVendaEcfFiscais.MoveNext
                Wend
            End If
            Set TblConsVendaEcfFiscais = Nothing
            FormName.Termometro.Value = FormName.Termometro.Max
            Set TblConsVendaEcf = Nothing
        End If
    End If
    '******************************************************************************************************************
    FormName.Termometro.Visible = False
    Screen.MousePointer = 0
    FormName.Termometro.Visible = False
    Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
End Sub
