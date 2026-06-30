Attribute VB_Name = "Modulo_SqlLdr"
Global SqlLdrBuf As Integer
Global SqlLdrNome(200, 10) As String
Global SqlLdrArquivo(10) As String
Global SqlLdrCpo As String
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Function SqlLdrTx(ByVal Proprietario As String, ByVal Tabela As String, Optional ByVal Campos As String = "")
    SqlLdrTx = FuncoesSqlLdrBibl000.Mod_SqlLdrTx(AbreTabela, UsuarioOracle, Tabela, Campos)
End Function
Public Function SqlLdrCtl(ByVal Proprietario As String, ByVal Tabela As String, ByVal ArquivoTxt As String, ByVal Buffer As Integer, ByVal Direct As Boolean)
    ServicoOracle = ConexaoOracle
    SqlLdrCtl = FuncoesSqlLdrBibl000.Mod_SqlLdrCtl(AbreTabela, UsuarioOracle, Tabela, ArquivoTxt, Buffer, Direct)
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
    '****************************************************************************************************************************
    Dim Lin                                                                    As Integer
    '****************************************************************************************************************************
    Dim Col                                                                    As Integer
    '****************************************************************************************************************************
    Dim ColOk                                                                  As Boolean
    '****************************************************************************************************************************
    Dim ColTam(99)                                                             As Integer
    '****************************************************************************************************************************
    Dim ColNom(99)                                                             As String
    '****************************************************************************************************************************
    Dim ColTip(99)                                                             As String
    '****************************************************************************************************************************
    ArqBad = Replace(UCase(ArquivoTxt), ".TXT", ".BAD")
    '****************************************************************************************************************************
    If ArquivExiste(ArqBad) = True Then
        Kill Replace(UCase(ArquivoTxt), ".TXT", ".BAD")
    End If
    '****************************************************************************************************************************
    SqlLdrExe = FuncoesSqlLdrBibl000.Mod_SqlLdrExe(AbreTabela, ArquivoTxt)
    '****************************************************************************************************************************
    If ArquivExiste(ArqBad) = True Then
        '************************************************************************************************************************
        ArqCtl = Replace(UCase(ArquivoTxt), ".TXT", ".CTL")
        '************************************************************************************************************************
        ArqLgg = Replace(UCase(ArquivoTxt), ".TXT", ".LOG")
        '************************************************************************************************************************
        ArqLog = Replace(UCase(ArquivoTxt), ".TXT", "LOG.TXT")
        '************************************************************************************************************************
        Open ArqBad For Input As #101
        '************************************************************************************************************************
        Open ArqLog For Output As #102
        '************************************************************************************************************************
        Col = 0
        ColOk = False
        '************************************************************************************************************************
        Open ArqCtl For Input As #100
        While Not (EOF(100))
            Line Input #100, WW
            If Left(WW, 1) = "(" Then
                ColOk = True
            End If
            If ColOk = True Then
                Col = Col + 1
                If Col = 1 Then
                    ColNom(Col) = Trim(MOcor_Entre(WW, "(", " "))
                Else
                    ColNom(Col) = Trim(MOcor_Entre(WW, " ", " "))
                End If
                '****************************************************************************************************************
                ColTam(Col) = Trim(MOcor_Entre(Mid(WW, 2), "(", ")"))
                '****************************************************************************************************************
                If InStr(UCase(WW), "CHAR") <> 0 Then ColTip(Col) = "L"
                If InStr(UCase(WW), "DATE") <> 0 Then ColTip(Col) = "M"
                If InStr(UCase(WW), "FLOAT") <> 0 Then ColTip(Col) = "R"
                '****************************************************************************************************************
            End If
            If Right(Trim(WW), 1) = ")" Then
                ColOk = False
            End If
        Wend
        Close #100
        '************************************************************************************************************************
        Lin = 0
        '************************************************************************************************************************
        For ALoop = 1 To Col
            If Len(ColNom(ALoop)) > ColTam(ALoop) Then
               ColTam(ALoop) = Len(ColNom(ALoop))
            End If
            Lin = Lin + ColTam(ALoop) + 1
        Next ALoop
        Lin = Lin - 1
        '************************************************************************************************************************
        Print #102, String(Lin, "#")
        Print #102, MCenterSt("L O G     E S T R U T U R A S", Lin)
        Print #102, String(Lin, "#")
        '************************************************************************************************************************
        Open ArqLgg For Input As #110
        While Not (EOF(110))
            Line Input #110, WW
            Print #102, WW
        Wend
        '************************************************************************************************************************
        Close #110
        '************************************************************************************************************************
        Print #102, String(Lin, "#")
        Print #102,
        Print #102,
        '************************************************************************************************************************
        
        
        
        '************************************************************************************************************************
        Print #102, String(Lin, "#")
        Print #102, MCenterSt("R E G I S T R O S    R E J E I T A D O S", Lin)
        Print #102, String(Lin, "#")
        '************************************************************************************************************************
        
        '************************************************************************************************************************
        For ALoop = 1 To Col
            If ColTip(ALoop) = "L" Then Print #102, MLeftSt(ColNom(ALoop), ColTam(ALoop)) + " ";
            If ColTip(ALoop) = "M" Then Print #102, MCenterSt(ColNom(ALoop), ColTam(ALoop)) + " ";
            If ColTip(ALoop) = "R" Then Print #102, MRightSt(ColNom(ALoop), ColTam(ALoop)) + " ";
        Next ALoop
        Print #102,
        Print #102, String(Lin, "-")
        '************************************************************************************************************************
        While Not (EOF(101))
            Line Input #101, WW
            For ALoop = 1 To Col
                If ColTip(ALoop) = "L" Then Print #102, MLeftSt(MOcor_Busca(WW, ALoop, ";"), ColTam(ALoop)) + " ";
                If ColTip(ALoop) = "M" Then Print #102, MCenterSt(MOcor_Busca(WW, ALoop, ";"), ColTam(ALoop)) + " ";
                If ColTip(ALoop) = "R" Then Print #102, MRightSt(PFormat(MOcor_Busca(WW, ALoop, ";"), String(ColTam(ALoop) - 4, "9") + "#,##"), ColTam(ALoop)) + " ";
            Next ALoop
            Print #102,
        Wend
        '************************************************************************************************************************
        Print #102, String(Lin, "#")
        '************************************************************************************************************************
        Close #101
        Close #102
        '************************************************************************************************************************
        Set Chamada = CreateObject("Wscript.Shell")
        Chamada.Run "Notepad.Exe " + ArqLog, 1, 1
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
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
