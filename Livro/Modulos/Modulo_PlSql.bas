Attribute VB_Name = "Modulo_PSql"
Global ErrStatus As String
Global ErrPk As Boolean
Global ErrSql As Boolean
Global ErrSqlOk As Boolean
Global FGrid As Boolean
Global PSqlCommitMax As Double
Global PSqlCommitQtd As Double
Global PSqlMilRegTimer As Integer
Global PSqlUltRegTimer As String
Global SqlInsert As String
Global SqlUpdate As String
Dim Sql_PSql As String
Public Function PDECODE(ByVal CaseIf As Variant, ByVal CaseResult As Variant, ByVal CaseThen As Variant, ByVal CaseElse As Variant) As Variant
    PDECODE = FuncoesPlSqlBibl000.Mod_PDECODE(CaseIf, CaseResult, CaseThen, CaseElse)
End Function
Public Function PFormat(Valor As Variant, Mascara As String) As String
    PFormat = FuncoesPlSqlBibl000.Mod_PFormat(Valor, Mascara)
End Function
Public Function PLstCount(Lista As Object) As Integer
    PLstCount = FuncoesPlSqlBibl000.Mod_PLstCount(Lista)
End Function
Public Function PLstMax(ByVal Lista As Object, ByVal Tamanho As Integer, Optional LMRD As String = "L", Optional Selecionado As Boolean, Optional InicioMid As Integer, Optional SqlLista As Boolean = True) As String
    PLstMax = FuncoesPlSqlBibl000.Mod_PLstMax(Lista, Tamanho, LMRD, Selecionado, InicioMid, SqlLista)
End Function
Public Function PLstMin(ByVal Lista As Object, ByVal Tamanho As Integer, Optional LMRD As String = "L", Optional Selecionado As Boolean, Optional InicioMid As Integer, Optional SqlLista As Boolean = True) As String
    PLstMin = FuncoesPlSqlBibl000.Mod_PLstMin(Lista, Tamanho, LMRD, Selecionado, InicioMid, SqlLista)
End Function
Public Function PLstSel(ByVal WA As String, ByVal Lista As Object, ByVal Tamanho As Integer, LMRD As String, Selecionado As Boolean, Optional ByVal Coluna As String = "") As String
    PLstSel = FuncoesPlSqlBibl000.Mod_PLstSel(AbreTabela, WA, Lista, Tamanho, LMRD, Selecionado, Coluna)
    Sleep (3000)
End Function
Public Function PSqlCommit(ByVal Transation As String, Optional ByVal MaxTransation As Double = 20000, Optional ByVal PerTransation As Double = 100)
    PSqlCommit = FuncoesPlSqlBibl000.Mod_PSqlCommit(Transation, MaxTransation, PerTransation)
End Function
Public Function PSqlWHEREAnd(ByVal SqlTmp As String, Optional OnlyAndWHERE As Boolean = False) As String
    PSqlWHEREAnd = FuncoesPlSqlBibl000.Mod_PSqlWHEREAnd(SqlTmp, OnlyAndWHERE)
End Function
Public Function PSqlMesAno(Optional ByVal TabCol As String = "Data", Optional ByVal DataBase As String = "WorkEmp") As String
    PSqlMesAno = FuncoesPlSqlBibl000.Mod_PSqlMesAno(TabCol, DataBase)
End Function
Public Function PSqlIn(ByVal Campos As String) As String
    PSqlIn = FuncoesPlSqlBibl000.Mod_PSqlIn(Campos)
End Function
Public Function PSqlRegistro(ByVal Tabela As String, ByVal EmpresaBasica As String) As String
    SQL = " SELECT Registro " + Chr(13)
    SQL = SQL + " FROM ( " + Chr(13)
    SQL = SQL + "  SELECT " + MSqlStr(EmpresaBasica) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
    SQL = SQL + "  MINUS" + Chr(13)
    SQL = SQL + "  SELECT Registro FROM " + Tabela + " WHERE Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + "  )" + Chr(13)
    SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
    Set TblPSqlRegistro = AbreTabela.SqlSELECT(SQL)
    PSqlRegistro = TblPSqlRegistro("Registro")
    Set TblPSqlRegistro = Nothing
End Function
Public Function PSqlRegDisp(ByVal Tabela As String, Optional ByVal TabCol As String = "Codigo", Optional ByVal CodIni As String = "0001", Optional ByVal CodFim As String = "9999", Optional ByVal EmpFil As String = "00", Optional ByVal EmpCol As String = "Empresa", Optional ByVal Mascara As String = "") As String
    PSqlRegDisp = FuncoesPlSqlBibl000.Mod_PSqlRegDisp(AbreTabela, Tabela, TabCol, CodIni, CodFim, EmpFil, EmpCol, Mascara)
End Function
Public Function PSqlRegTimer(Optional ByVal Tamanho As Integer = 10, Optional ByVal Chave As String) As String
    PSqlRegTimer = FuncoesPlSqlBibl000.Mod_PSqlRegTimer(Tamanho, Chave)
End Function
Public Function PSqlRegTimer2(Optional ByVal Tamanho As Integer = 10, Optional ByVal Chave As String) As String
    If Tamanho < 10 Then Tamanho = 10
    If Chave <> "" Then Chave = Trim(MFormat(Chave, "{" + String(Len(Chave), "9") + "}"))
100
    Dts = MFormat(Date - CDate("01/01/2005"), "####")
    Dth = Mid(Time, 1, 2) + Mid(Time, 4, 2) + Mid(Time, 7, 2) + MFormat(PSqlMilRegTimer, "##")
    PSqlMilRegTimer = PSqlMilRegTimer + 1
    If PSqlMilRegTimer = 100 Then PSqlMilRegTimer = 0
    If PSqlUltRegTimer >= Dts + Dth Then
      ' Sleep (0.01)
       GoTo 100
    End If
    PSqlUltRegTimer = Dts + Dth
    If Len(Chave + PSqlUltRegTimer) > Tamanho Then
       PSqlRegTimer2 = Right(String(Tamanho, "0") + DecToBase(Chave + PSqlUltRegTimer, 16), Tamanho)
    Else
       PSqlRegTimer2 = Right(String(Tamanho, "0") + Chave + PSqlUltRegTimer, Tamanho)
    End If
End Function
Public Function P_XML(Xml As String) As Boolean
     Set Parametro1 = Comando.CreateParameter("XML", adLongVarChar, adParamInput, Len(Xml))
    SQL_PB = "P_XML"
    Comando.ActiveConnection = Arquivo
    Comando.CommandText = SQL_PB
    Comando.Parameters.Append Parametro1
    SQL_PB = "P_XML"
    With Comando
        .Parameters(0).Value = Xml
        .CommandType = adCmdStoredProc
        .Execute
    End With
End Function
Function PSqlLike(ByVal Campo As String, ByVal Filtrar As String) As String
    PSqlLike = FuncoesPlSqlBibl000.Mod_PSqlLike(Campo, Filtrar)
End Function
Function PSqlLikes(ByVal Campo As String, ByVal Filtrar As String) As String
    PSqlLikes = FuncoesPlSqlBibl000.Mod_PSqlLikes(Campo, Filtrar)
End Function
Function PSqlUpDate(ByVal SqlUpdate As String, ByVal SqlInsert As String)
    PSqlUpDate = FuncoesPlSqlBibl000.Mod_PSqlUpDate(AbreTabela, SqlUpdate, SqlInsert)
End Function
Function PSqlInsert(ByVal SqlInsert As String)
    PSqlInsert = FuncoesPlSqlBibl000.Mod_PSqlInsert(AbreTabela, SqlInsert)
End Function
Function PSqlCount(ByVal Query As String) As Double
    PSqlCount = FuncoesPlSqlBibl000.Mod_PSqlCount(AbreTabela, Query)
End Function
Function PSqlMinQuery(ByRef Query As String, Coluna As String) As Variant
    PSqlMinQuery = FuncoesPlSqlBibl000.Mod_PSqlMinQuery(AbreTabela, Query, Coluna)
End Function
Function PSqlMaxQuery(ByRef Query As String, Coluna As String) As Variant
    PSqlMaxQuery = FuncoesPlSqlBibl000.Mod_PSqlMaxQuery(AbreTabela, Query, Coluna)
End Function
Function PSqlMinTab(ByVal Tabela As String, Coluna As String, Optional ByVal WHERE As String = "") As Variant
    PSqlMinTab = FuncoesPlSqlBibl000.Mod_PSqlMinTab(AbreTabela, Tabela, Coluna, WHERE)
End Function
Function PSqlMaxTab(ByVal Tabela As String, Coluna As String, Optional ByVal WHERE As String = "") As Variant
    PSqlMaxTab = FuncoesPlSqlBibl000.Mod_PSqlMaxTab(AbreTabela, Tabela, Coluna, WHERE)
End Function
Function PSqlTabCpo(ByVal Tabela As String) As String
    PSqlTabCpo = FuncoesPlSqlBibl000.Mod_PSqlTabCpo(AbreTabela, Tabela)
End Function
Function PSqlEliminaDuplos(ByVal Tabela As String, ByVal Chave, ByVal Parametro)
    PSqlEliminaDuplos = FuncoesPlSqlBibl000.Mod_PSqlEliminaDuplos(AbreTabela, Tabela, Chave, Parametro)
End Function
Public Function PSqlMaxReg(ByVal Tabela As String, Optional ByVal TabCol As String = "Registro", Optional ByVal Empresa As Boolean = False) As String
    PSqlMaxReg = FuncoesPlSqlBibl000.Mod_PSqlMaxReg(AbreTabela, Tabela, TabCol, Empresa)
End Function
Public Function PSqlRegSeq(ByVal Tabela As String, Optional ByVal Empresa As String = "00", Optional ByVal EmpReg As Boolean = False, Optional ByVal Refresh_SNZ As String = "N", Optional ByVal Progressivo As Boolean = False) As String
    PSqlRegSeq = FuncoesPlSqlBibl000.Mod_PSqlRegSeq(Arquivo, AbreTabela, Tabela, Empresa, EmpReg, Refresh_SNZ, Progressivo)
End Function
Public Function PSqlCodDisp(ByVal Tabela As String, Optional ByVal TabCol As String = "Codigo", Optional ByVal CodIni As String = "00001-9", Optional ByVal CodFim As String = "99999-9", Optional ByVal EmpFil As String = "00", Optional ByVal EmpCol As String = "Empresa") As String
    PSqlCodDisp = FuncoesPlSqlBibl000.Mod_PSqlCodDisp(AbreTabela, Tabela, TabCol, CodIni, CodFim, EmpFil, EmpCol)
End Function
Public Function PSqlRegTimerNum(Tabela As String, Optional ByVal Tamanho As Integer = 7, Optional Coluna As String = "Registro", Optional ByVal Anterior = "") As String
    PSqlRegTimerNum = FuncoesPlSqlBibl000.Mod_PSqlRegTimerNum(AbreTabela, Tabela, Tamanho, Coluna, Anterior)
End Function
Public Function ReplicaEstrutura(ByVal TabelaOrigem As String, ByVal TabelaDestino As String, ByVal CriarTabela As Boolean, ByRef Formulario As Object)
    ReplicaEstrutura = FuncoesPlSqlBibl000.Mod_ReplicaEstrutura(AbreTabela, TabelaOrigem, TabelaDestino, CriarTabela, Formulario)
End Function
