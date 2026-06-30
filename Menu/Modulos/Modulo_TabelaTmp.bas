Attribute VB_Name = "Modulo_TabelaTmp"
Public Function CriaTabelaGlobal(ByVal TblNome As String, ByVal TblIndice As String) As Boolean
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        '*************************************************************************************************************************
        SQL = "DROP TABLE " + TblNome
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "CREATE  TEMPORARY TABLE " + TblNome + " AS SELECT * FROM  " + Replace(UCase(TblNome), "TMP", "")
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "CREATE INDEX  IX_" + TblNome + " ON " + TblNome + " USING BTREE (" + TblIndice + ")"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        CriaTabelaGlobal = True
        Exit Function
    End If
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        Dim TabPrincipal                                                                As Boolean
        Dim TabTemporaria                                                               As Boolean
        Dim Sinonimo                                                                    As Boolean
        '*************************************************************************************************************************
        TabPrincipal = TabelaExiste(CaminhoOracle + "." + Replace(UCase(TblNome), "TMP", ""))
        TabTemporaria = TabelaExiste(CaminhoOracle + "." + UCase(TblNome))
        '*************************************************************************************************************************
        If TabPrincipal = True And TabTemporaria = True Then
            CriaTabelaGlobal = True
            Exit Function
        End If
        '*************************************************************************************************************************
        On Error Resume Next
        '*************************************************************************************************************************
        Sinonimo = SinonimoExiste(UCase(TblNome))
        '*************************************************************************************************************************
        If TabTemporaria = False And Sinonimo = True Then
            SQL = "DROP PUBLIC SYNONYM " + UCase(TblNome)
            AbreTabela.SqlSELECT (SQL)
        End If
        '*************************************************************************************************************************
        If TabPrincipal = False And TabTemporaria = True Then
            SQL = "DROP TABLE " + CaminhoOracle + "." + UCase(TblNome)
            AbreTabela.SqlSELECT (SQL)
            CriaTabelaGlobal = False
            MsgBox "NÃO EXISTE A TABELA OU SINONIMO PARA TABELA" + Chr(13) + Chr(13) + CaminhoOracle + "." + UCase(TblNome), vbExclamation, "Atenção !!!"
            Exit Function
        End If
        '*************************************************************************************************************************
        If TabPrincipal = True And TabTemporaria = False Then
            On Error GoTo Erros:
            SQL = " SELECT TABLE_NAME FROM ALL_TABLES" + Chr(13)
            SQL = SQL + " WHERE TABLE_NAME = " + MSqlStr(UCase(TblNome)) + Chr(13)
            SQL = SQL + " AND   TABLESPACE_NAME IS NULL" + Chr(13)
            SQL = SQL + " AND   OWNER = " + MSqlStr(UCase(CaminhoOracle))
            Set TblConsMod = AbreTabela.SqlSELECT(SQL)
            If TblConsMod.EOF Then
                '*****************************************************************************************************************
                SQL = "CREATE GLOBAL TEMPORARY TABLE " + CaminhoOracle + "." + UCase(TblNome) + " ON COMMIT PRESERVE ROWS AS  SELECT * FROM " + Replace(Replace(UCase(TblNome), "LSTTMP", ""), "TMP", "")
                AbreTabela.SqlSELECT (SQL)
                Arquivo.Close
                Set Arquivo = New Connection
                With Arquivo
                    .ConnectionString = Conn
                    .CursorLocation = adUseServer
                    .Open
                End With
                '*****************************************************************************************************************
                '********************************* ROLE **************************************************************************
                '*****************************************************************************************************************
                On Error Resume Next
                SQL = "SET ROLE ROL_LINNER IDENTIFIED BY INFORMATICA"
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                SQL = "SELECT * FROM " + UsuarioOracle + ".WorkEmp"
                Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
                '*****************************************************************************************************************
                SQL = "DROP PUBLIC SYNONYM " + UCase(TblNome) + " FOR " + CaminhoOracle + "." + UCase(TblNome)
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                SQL = "CREATE PUBLIC SYNONYM " + UCase(TblNome) + " FOR " + CaminhoOracle + "." + UCase(TblNome)
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                SQL = "CREATE INDEX IX_" + UCase(TblNome) + " ON " + CaminhoOracle + "." + UCase(TblNome) + " (" + TblIndice + ")"
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
            End If
            Set TblConsMod = Nothing
            CriaTabelaGlobal = True
        End If
        Exit Function
    End If
Erros:
        If InStr(UCase(SQL), "DROP") <> 0 Then On Error Resume Next
        CriaTabelaGlobal = False
End Function

