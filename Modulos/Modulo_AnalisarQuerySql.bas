Attribute VB_Name = "Modulo_AnalisarQuerySql"
Global AnalisarQuerySql As Boolean
Public Function AnalisarQuery() As Boolean
    If TabelaExiste("AnalisarQuerySql") = False Then
        '****************************************************************************************************************
        SQL = " CREATE TABLE Linner.AnalisarQuerySql" + Chr(13)
        SQL = SQL + " (Analisar   Varchar2(1)    NULL)"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************
        SQL = " INSERT INTO Linner.AnalisarQuerySql" + Chr(13)
        SQL = SQL + " SELECT NULL FROM DUAL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************
    End If
    '********************************************************************************************************************
    SQL = " SELECT * FROM Linner.AnalisarQuerySql"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If MNull(TblCons("Analisar")) = "" Then
       AnalisarQuery = False
    Else
       AnalisarQuery = True
    End If
    Set TblCons = Nothing
    '***************************************************************************************************************
    If ArquivExiste("C:\LINNER\SQL.TXT") Then Kill "C:\LINNER\SQL.TXT"
End Function
