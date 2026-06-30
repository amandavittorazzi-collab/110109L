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
    Dim FIL As String
         '************************************************************************************************************************
        TabTmp = UCase("T" + UsuarioCodigo + "_Fil_" + Right(PFormat(Timer * 100, "99999999#####"), 5) + "_TMP")
        '************************************************************************************************************************
        BufferFile = FreeFile()
        '************************************************************************************************************************
        Open PastaLinner + "Control.Txt" For Output As #BufferFile
        For LoopLstSel = 0 To Lista.ListCount - 1
            If Selecionado = False Or (Selecionado = True And Lista.Selected(LoopLstSel) = True) Then
                If Left(LMRD, 1) = "M" Then
                    Print #BufferFile, Trim(Mid(Lista.List(LoopLstSel), Mid(LMRD, 2), Tamanho))
                End If
                If Left(LMRD, 1) = "L" Then
                    Print #BufferFile, Trim(Left(Lista.List(LoopLstSel), Tamanho))
                End If
                If Left(LMRD, 1) = "R" Then
                    Print #BufferFile, Trim(Right(Lista.List(LoopLstSel), Tamanho))
                End If
                If Left(LMRD, 1) = "D" Then
                    If Mid(Lista.List(LoopLstSel), 3, 1) = "/" And Mid(Lista.List(LoopLstSel), 5, 1) = "/" Then
                       Print #BufferFile, Trim(Right(Lista.List(LoopLstSel), Tamanho))
                    Else
                       Print #BufferFile, Trim(Right(Lista.List(LoopLstSel), Tamanho))
                    End If
                End If
            End If
        Next LoopLstSel
        Close #BufferFile
        '************************************************************************************************************************
        Sql_PSql = "DROP TABLE " + TabTmp
        AbreTabela.SqlSELECT (Sql_PSql)
        '************************************************************************************************************************
        Sql_PSql = "CREATE TABLE " + TabTmp + Chr(13)
        If Left(LMRD, 1) <> "D" Then
           If UsuarioBanco = "PG" Then
              Sql_PSql = Sql_PSql + " (Filtro   VARCHAR(" + CStr(Tamanho + 100) + "))"
           Else
              Sql_PSql = Sql_PSql + " (Filtro   VARCHAR2(" + CStr(Tamanho) + "))"
           End If
        Else
           Sql_PSql = Sql_PSql + " (Filtro   DATE)"
        End If
        AbreTabela.SqlSELECT (Sql_PSql)
        '************************************************************************************************************************
        Open PastaLinner + "Control.Txt" For Input As #BufferFile
        While Not (EOF(BufferFile))
            Line Input #BufferFile, WWSql_PSql
            Sql_PSql = "INSERT INTO " + TabTmp + "(Filtro)" + Chr(13)
            Sql_PSql = Sql_PSql + " VALUES ("
            If Left(LMRD, 1) <> "D" Then
               Sql_PSql = Sql_PSql + MSqlStr(WWSql_PSql) + ")"
            Else
               Sql_PSql = Sql_PSql + MSqlDat(WWSql_PSql) + ")"
            End If
            AbreTabela.SqlSELECT (Sql_PSql)
        Wend
        Close #BufferFile
        '************************************************************************************************************************
        Sql_PSql = "CREATE INDEX " + TabTmp + " ON " + TabTmp + " (Filtro) TABLESPACE INDICES COMPUTE STATISTICS"
        AbreTabela.SqlSELECT (Sql_PSql)
        '************************************************************************************************************************
        If UCase(WA) = UCase("W") Then
           PLstSel = " WHERE " + Coluna + " IN (SELECT Filtro FROM " + TabTmp + ")"
        Else
           PLstSel = " AND   " + Coluna + " IN (SELECT Filtro FROM " + TabTmp + ")"
        End If
        '************************************************************************************************************************
        
    Exit Function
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
Public Function PSqlRegDisp(ByVal Tabela As String, Optional ByVal TabCol As String = "Codigo", Optional ByVal CodIni As String = "0001", Optional ByVal CodFim As String = "9999", Optional ByVal EmpFil As String = "00", Optional ByVal EmpCol As String = "Empresa", Optional ByVal Mascara As String = "") As String
    PSqlRegDisp = FuncoesPlSqlBibl000.Mod_PSqlRegDisp(AbreTabela, Tabela, TabCol, CodIni, CodFim, EmpFil, EmpCol, Mascara)
End Function
Public Function PSqlRegTimer(Optional ByVal Tamanho As Integer = 10, Optional ByVal Chave As String) As String
    PSqlRegTimer = FuncoesPlSqlBibl000.Mod_PSqlRegTimer(Tamanho, Chave)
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
    If UsuarioBanco = "PG" Then
        SQLRegSeq = " SELECT Character_Maximum_Length" + Chr(13)
        SQLRegSeq = SQLRegSeq + " FROM   Information_Schema.Columns" + Chr(13)
        SQLRegSeq = SQLRegSeq + " WHERE UPPER (Table_Name) = " + MSqlStr(UCase(Tabela)) + Chr(13)
        SQLRegSeq = SQLRegSeq + " AND   UPPER (Column_Name) = " + MSqlStr(UCase(TabCol))
        Set TblCons = AbreTabela.SqlSELECT(SQLRegSeq)
        Tam = TblCons(0)
        Set TblCons = Nothing
        SQLRegSeq = "SELECT MAX(" + TabCol + ") FROM " + Tabela
        If Empresa = True Then
           SQLRegSeq = SQLRegSeq + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQLRegSeq)
        If EmpReg = True Then
           PSqlMaxReg = Empresa + PFormat(MVal(Mid(MNull(TblCons(0)), 3)) + 1, String(Tam - 2, "#"))
        Else
           PSqlMaxReg = PFormat(MVal(TblCons(0)) + 1, String(Tam, "#"))
        End If
        Set TblCons = Nothing
    Else
        PSqlMaxReg = FuncoesPlSqlBibl000.Mod_PSqlMaxReg(AbreTabela, Tabela, TabCol, Empresa)
    End If
End Function
Public Function PSqlRegSeq(ByVal Tabela As String, Optional ByVal Empresa As String = "00", Optional ByVal EmpReg As Boolean = False, Optional ByVal Refresh_SNZ As String = "N", Optional ByVal Progressivo As Boolean = False, Optional ByVal TabCol As String = "Registro") As String
    If UsuarioBanco = "PG" Then
        SQLRegSeq = " SELECT Character_Maximum_Length" + Chr(13)
        SQLRegSeq = SQLRegSeq + " FROM   Information_Schema.Columns" + Chr(13)
        SQLRegSeq = SQLRegSeq + " WHERE UPPER (Table_Name) = " + MSqlStr(UCase(Tabela)) + Chr(13)
        SQLRegSeq = SQLRegSeq + " AND   UPPER (Column_Name) = " + MSqlStr(UCase(TabCol))
        Set TblCons = AbreTabela.SqlSELECT(SQLRegSeq)
        Tam = TblCons(0)
        Set TblCons = Nothing
        SQLRegSeq = "SELECT MAX(" + TabCol + ") FROM " + Tabela
        If Empresa <> "00" Then
           SQLRegSeq = SQLRegSeq + " WHERE Empresa = " + MSqlStr(Empresa)
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQLRegSeq)
        If EmpReg = True Then
           PSqlRegSeq = Empresa + PFormat(MVal(Mid(MNull(TblCons(0)), 3)) + 1, String(Tam - 2, "#"))
        Else
           PSqlRegSeq = PFormat(MVal(TblCons(0)) + 1, String(Tam, "#"))
        End If
        Set TblCons = Nothing
    Else
        PSqlRegSeq = FuncoesPlSqlBibl000.Mod_PSqlRegSeq(Arquivo, AbreTabela, Tabela, Empresa, EmpReg, Refresh_SNZ, Progressivo)
    End If
End Function
Public Function PSqlCodDisp(ByVal Tabela As String, Optional ByVal TabCol As String = "Codigo", Optional ByVal CodIni As String = "00001-9", Optional ByVal CodFim As String = "99999-9", Optional ByVal EmpFil As String = "00", Optional ByVal EmpCol As String = "Empresa") As String
    '****************************************************************************************************************************
    Dim PSql As String
    '****************************************************************************************************************************
    PSql = " SELECT Codigo " + Chr(13)
    PSql = PSql + " FROM (" + Chr(13)
    PSql = PSql + "       SELECT Codigo FROM CodigoPadrao" + Chr(13)
    PSql = PSql + "       WHERE Codigo " + MSqlStrBt(CodIni, CodFim) + Chr(13)
    PSql = PSql + "       MINUS " + Chr(13)
    PSql = PSql + "       SELECT " + TabCol + " AS  Codigo FROM " + Tabela + Chr(13)
    PSql = PSql + "       WHERE " + TabCol + MSqlStrBt(CodIni, CodFim) + Chr(13)
    If EmpFil <> "00" Then
        PSql = PSql + "       AND " + EmpCol + " = " + MSqlStr(EmpFil) + Chr(13)
    End If
    PSql = PSql + "      ) A" + Chr(13)
    PSql = PSql + " WHERE ROWNUM = 1"
    Set TblPSql = AbreTabela.SqlSELECT(PSql)
    If TblPSql.EOF Then
       PSqlCodDisp = ""
    Else
       PSqlCodDisp = TblPSql("Codigo")
    End If
    Set TblPSql = Nothing
    Exit Function
End Function
Public Function PSqlRegTimerNum(Tabela As String, Optional ByVal Tamanho As Integer = 7, Optional Coluna As String = "Registro", Optional ByVal Anterior = "") As String
    PSqlRegTimerNum = FuncoesPlSqlBibl000.Mod_PSqlRegTimerNum(AbreTabela, Tabela, Tamanho, Coluna, Anterior)
End Function
Public Function ReplicaEstrutura(ByVal TabelaOrigem As String, ByVal TabelaDestino As String, ByVal CriarTabela As Boolean, ByRef Formulario As Object)
    ReplicaEstrutura = FuncoesPlSqlBibl000.Mod_ReplicaEstrutura(AbreTabela, TabelaOrigem, TabelaDestino, CriarTabela, Formulario)
End Function
