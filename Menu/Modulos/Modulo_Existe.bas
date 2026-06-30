Attribute VB_Name = "Modulo_Existe"
Function ArquivExiste(ByVal FileName As String) As Boolean
    ArquivExiste = FuncoesExisteBibl000.Mod_ArquivExiste(FileName)
End Function
Public Function WhileArquivExiste(ByVal FileName As String)
    WhileArquivExiste = FuncoesExisteBibl000.Mod_WhileArquivExiste(FileName)
End Function
Public Function WhileNotArquivExiste(ByVal FileName As String)
    WhileNotArquivExiste = FuncoesExisteBibl000.Mod_WhileNotArquivExiste(FileName)
End Function
Public Function ArquivCopy(ByVal FileOrigin As String, ByVal FileDestiny As String, Optional ByVal KillFile As Boolean = False)
    ArquivCopy = FuncoesExisteBibl000.Mod_ArquivCopy(FileOrigin, FileDestiny, KillFile)
End Function
Public Function ArquivKill(ByVal FileName As String)
    ArquivKill = FuncoesExisteBibl000.Mod_ArquivKill(FileName)
End Function
Public Function OpenFile(ByVal Arq As String) As Boolean
    OpenFile = FuncoesExisteBibl000.Mod_OpenFile(Arq)
End Function
Public Function RegistroExiste(ByVal TableName As String, ByVal ColunsName As String, ByVal Values As String) As Boolean
    RegistroExiste = FuncoesExisteBibl000.Mod_RegistroExiste(AbreTabela, TableName, ColunsName, Values)
End Function
Public Function TabelaExiste(ByVal TableName As String) As Boolean
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = " SELECT TableName FROM Pg_Catalog.Pg_Tables WHERE  UPPER (TableName) = " + MSqlStr(MRight(UCase(TableName), ".")) + " AND  UPPER (SchemaName) = " + MSqlStr(UCase("LINNER"))
        Set TblConsTabelaExiste = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsTabelaExiste.EOF) Then
            TabelaExiste = True
        Else
            TabelaExiste = False
        End If
        Set TblConsTabelaExiste = Nothing
        Exit Function
    End If
        '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = " SELECT Table_Name FROM USER_TABLES WHERE  UPPER (Table_Name) = " + MSqlStr(MRight(UCase(TableName), "."))
        Set TblConsTabelaExiste = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsTabelaExiste.EOF) Then
            TabelaExiste = True
        Else
            TabelaExiste = False
        End If
        Set TblConsTabelaExiste = Nothing
        Exit Function
    End If
    '*****************************************************************************************************************************
End Function
Function SinonimoExiste(ByVal TableName As String) As Boolean
        Dim SQLSinonimoExiste As String
        SQLSinonimoExiste = " SELECT TABLE_OWNER FROM ALL_SYNONYMS WHERE SYNONYM_NAME = " + MSqlStr(UCase(TableName)) + " AND   OWNER IN ('PUBLIC')"
        Set TblSinonimoExiste = AbreTabela.SqlSELECT(SQLSinonimoExiste)
        If TblSinonimoExiste.EOF Then
           SinonimoExiste = False
        Else
           SinonimoExiste = True
        End If
        Set TblSinonimoExiste = Nothing
End Function
Public Function SequenceExiste(ByVal SequenceName As String) As Boolean
    If UsuarioBanco = "PG" Then
        SQL = " SELECT Sequencename FROM Pg_Sequences WHERE  UPPER (Sequencename) = " + MSqlStr(Replace(UCase(SequenceName), "LINNER.", "")) + " AND  UPPER (SchemaName) = " + MSqlStr(UCase("LINNER"))
        Set TblConsSequenceExiste = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSequenceExiste.EOF) Then
            SequenceExiste = True
        Else
            SequenceExiste = False
        End If
        Set TblConsSequenceExiste = Nothing
        Exit Function
    End If
    SequenceExiste = FuncoesExisteBibl000.Mod_SequenceExiste(AbreTabela, SequenceName)
End Function
Function PathExiste(ByVal Folder As String) As Boolean
    PathExiste = False
    If Trim(MNull(Folder)) = "" Then GoTo 100
    If Right(Folder, 1) <> "\" Then Folder = Folder + "\"
    On Error GoTo 100
    If Dir$(Folder, vbDirectory) <> "" Then
       PathExiste = True
    End If
100
End Function
