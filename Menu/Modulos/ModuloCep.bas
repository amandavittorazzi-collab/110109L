Attribute VB_Name = "ModuloCep"
Global CepPadrao As String
'********************************************************************************************************************************
'EXCLUIR DIM CEPPADRAO DE TODOS OS FORMULARIOS
'********************************************************************************************************************************
Sub VerCepPadrao()
    If CepPadrao = "" Then Exit Sub
    SQL = " SELECT Codigo FROM Cep WHERE Codigo = " + MSqlStr(CepPadrao)
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    If TblConsCep.EOF Then
        SQL = " SELECT * FROM CepPadrao WHERE Codigo = " + MSqlStr(CepPadrao)
        Set TblConsCepPadrao = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCepPadrao.EOF) Then
            SQL = " INSERT INTO Cep ("
            SQL = SQL + " Codigo" + ", "
            SQL = SQL + " Nome" + ", "
            SQL = SQL + " Endereco" + ", "
            SQL = SQL + " Bairro" + ", "
            SQL = SQL + " Pais" + ", "
            SQL = SQL + " Uf" + ") "
            SQL = SQL + " VALUES ("
            SQL = SQL + MSqlStr(TblConsCepPadrao("Codigo")) + ", "
            If Not IsNull(TblConsCepPadrao("Nome")) Then
                Cpo = TblConsCepPadrao("Nome"): Cpo = Replace(Cpo, "'", "´")
                SQL = SQL + MSqlStr(Cpo) + ", "
            Else
                SQL = SQL + " Null ,"
            End If
            If Not IsNull(TblConsCepPadrao("Endereco")) Then
                Cpo = TblConsCepPadrao("Endereco"): Cpo = Replace(Cpo, "'", "´")
                SQL = SQL + MSqlStr(Cpo) + ", "
            Else
                SQL = SQL + " Null ,"
            End If
            If Not IsNull(TblConsCepPadrao("Bairro")) Then
                Cpo = TblConsCepPadrao("Bairro"): Cpo = Replace(Cpo, "'", "´")
                If Not IsNull(TblConsCepPadrao("BairroFin")) Then
                    Cpo = Cpo + "/" + TblConsCepPadrao("BairroFin"): Cpo = Replace(Cpo, "'", "´")
                End If
                SQL = SQL + MSqlStr(Trim(Cpo)) + ","
            Else
                SQL = SQL + " Null ,"
            End If
            SQL = SQL + MSqlStr("1058") + ","
            If Not IsNull(TblConsCepPadrao("Uf")) Then
                Cpo = TblConsCepPadrao("Uf"): Cpo = Replace(Cpo, "'", "´")
                SQL = SQL + MSqlStr(Trim(Cpo)) + ") "
            Else
                SQL = SQL + " Null ) "
            End If
            SQL = Replace(SQL, "À", "A")
            SQL = Replace(SQL, "Á", "A")
            SQL = Replace(SQL, "À", "A")
            SQL = Replace(SQL, "À", "A")
            SQL = Replace(SQL, "Â", "A")
            SQL = Replace(SQL, "Ã", "A")
            SQL = Replace(SQL, "Ä", "A")
            SQL = Replace(SQL, "Ç", "C")
            SQL = Replace(SQL, "È", "E")
            SQL = Replace(SQL, "É", "E")
            SQL = Replace(SQL, "Ê", "E")
            SQL = Replace(SQL, "Ë", "E")
            SQL = Replace(SQL, "Ì", "I")
            SQL = Replace(SQL, "Í", "I")
            SQL = Replace(SQL, "Î", "I")
            SQL = Replace(SQL, "Ï", "I")
            SQL = Replace(SQL, "Ò", "O")
            SQL = Replace(SQL, "Ó", "O")
            SQL = Replace(SQL, "Ô", "O")
            SQL = Replace(SQL, "Õ", "O")
            SQL = Replace(SQL, "Ö", "O")
            SQL = Replace(SQL, "Ù", "U")
            SQL = Replace(SQL, "Ú", "U")
            SQL = Replace(SQL, "Û", "U")
            SQL = Replace(SQL, "Ü", "U")
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    Set TblConsCep = Nothing
    Set TblConsCepPadrao = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
