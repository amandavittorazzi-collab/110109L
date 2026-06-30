Attribute VB_Name = "Modulo_SqlLdr"
Global SqlLdrBuf As Integer
Global SqlLdrNome(200, 10) As String
Global SqlLdrArquivo(10) As String
Global SqlLdrCpo As String
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Function SqlLdrTx(ByVal Proprietario As String, ByVal Tabela As String, Optional ByVal Campos As String = "")
    SqlLdrTx = FuncoesSqlLdrBibl000.Mod_SqlLdrTx(AbreTabela, Proprietario, Tabela, Campos)
End Function
Public Function SqlLdrCtl(ByVal Proprietario As String, ByVal Tabela As String, ByVal ArquivoTxt As String, ByVal Buffer As Integer, ByVal Direct As Boolean)
    SqlLdrCtl = FuncoesSqlLdrBibl000.Mod_SqlLdrCtl(AbreTabela, Proprietario, Tabela, ArquivoTxt, Buffer, Direct)
    '****************************************************************************************************************************
    SqlLdrBuf = Buffer
    SqlLdrArquivo(Buffer) = ArquivoTxt
    '****************************************************************************************************************************
    Dim Arr() As String
    Arr = FuncoesSqlLdrBibl000.PropSqlLdrNome
    For ILoop = 0 To 200
         If Trim(Arr(ILoop, Buffer)) = "" Then Exit For
         SqlLdrNome(ILoop, Buffer) = Trim(Arr(ILoop, Buffer))
         If Trim(Arr(ILoop, Buffer)) = "" Then Exit For
    Next ILoop
    Open UCase(ArquivoTxt) For Output As #Buffer
End Function
Public Function SqlLdrExe(ByVal ArquivoTxt As String)
    SqlLdrExe = FuncoesSqlLdrBibl000.Mod_SqlLdrExe(AbreTabela, ArquivoTxt)
End Function
Public Sub SqlLdrExist()
    Call FuncoesSqlLdrBibl000.Mod_SqlLdrExist
End Sub
Public Function SqlLdr(ByVal Buffer As Integer, ByVal Cpo As String, ByVal Coluna As Integer)
    If MVal(Coluna) > MVal(SqlLdrNome(0, Buffer)) Then Exit Function
    If MVal(Coluna) < MVal(SqlLdrNome(0, Buffer)) Then
        If IsNull(Cpo) Then
            Print #Buffer, ";";
        Else
            Print #Buffer, Trim(CStr(Cpo)) + ";";
        End If
    Else
        If IsNull(Cpo) Then
            Print #Buffer, ";"
        Else
            Print #Buffer, Trim(CStr(Cpo)); ";"
        End If
    End If
End Function
Public Function SqlChr(Valor As String) As String
    SqlChr = ""
    For A = 1 To Len(Valor)
        SqlChr = SqlChr + "Chr(" + CStr(Asc(Mid(Valor, A, 1))) + ")"
        If A <> Len(Valor) Then
            SqlChr = SqlChr + " || "
        End If
    Next A
End Function