Attribute VB_Name = "ModuloSort"
Function Sort64(ByVal ArqOrigem As String, ByVal ArqDestino As String, ByVal Chave As String, Optional ByVal Ordem = "Cres")
    '---------------------------------------------------------------------------------------------------
    '---------------------------------------- SINTAX ---------------------------------------------------
    '---------------------------------------------------------------------------------------------------
    'ArqOrigem = TxtCaminho + "Grrf.Tmp"
    'ArqDestino = TxtCaminho + "Grrf.Cla"
    'Sort64 ArqOrigem, ArqDestino, "K 361,375 378,388 376,377"
    'Sort64 ArqOrigem, ArqDestino, "K 361,375 378,388DES 376,377"
    '---------------------------------------------------------------------------------------------------
    Screen.MousePointer = vbHourglass
    '---------------------------------------------------------------------------------------------------
    Dim ChaveSeq  As String
    Dim Linha     As String
    Dim PosIni    As Integer
    Dim PosOk     As Integer
    '---------------------------------------------------------------------------------------------------
    Dim Ini(99) As Integer
    Dim Fim(99) As Integer
    Dim Des(99) As Boolean
    Chave = ReplaceAll(UCase(Chave) + " ", "  ", " ")
    PosOk = MOcor(Chave, ",")
    PosIni = 0
    For Looping = 1 To PosOk
        PosIni = InStr(PosIni + 1, Chave, " ")
        ChaveSeq = MOcor_Entre(Replace(Chave, " D", "D"), " ", " ", PosIni)
        If InStr(ChaveSeq, "D") <> 0 Then Des(Looping) = True
        Ini(Looping) = MVal(MLeft(ChaveSeq, ","))
        Fim(Looping) = MVal(MRight(ChaveSeq, ","))
    Next Looping
    '---------------------------------------------------------------------------------------------------
    ArqTmp = MLeft(ArqDestino, ".") + "~Tmp"
    ArqTmpSor = MLeft(ArqDestino, ".") + "~Tms"
    If ArquivExiste(ArqTmpSor) Then Kill ArqTmpSor
    '---------------------------------------------------------------------------------------------------
    Open ArqOrigem For Input As #150
    Open ArqTmp For Output As #151
    While Not (EOF(150))
        Line Input #150, Linha
        CpoChave = ""
        For Looping = 1 To PosOk
            If Des(Looping) = False Then
               CpoChave = CpoChave + Left(Mid(Linha, Ini(Looping), Fim(Looping) - Ini(Looping) + 1) + Space(Fim(Looping) - Ini(Looping) + 1), Fim(Looping) - Ini(Looping) + 1)
            Else
               CpoChave = CpoChave + Invert(Left(Mid(Linha, Ini(Looping), Fim(Looping) - Ini(Looping) + 1) + Space(Fim(Looping) - Ini(Looping) + 1), Fim(Looping) - Ini(Looping) + 1))
            End If
        Next Looping
        Print #151, MLeftSt(CpoChave, 500) + Linha
    Wend
    Close #150
    Close #151
    '---------------------------------------------------------------------------------------------------
    If Left(Ordem, 1) = "C" Then CmdExe = "F:\UTIL\SORT64.EXE " + ArqTmp + " -o " + ArqTmpSor + " -k 1,500 -V -b"
    If Left(Ordem, 1) = "D" Then CmdExe = "F:\UTIL\SORT64.EXE " + ArqTmp + " -o " + ArqTmpSor + " -k 1,500 -V -b -r"
    '---------------------------------------------------------------------------------------------------
    RetVal = Shell(CmdExe, vbHide)
    '---------------------------------------------------------------------------------------------------
    WhileArquivExiste (ArqTmpSor)
    Open ArqTmpSor For Input As #150
    Open ArqDestino For Output As #151
    While Not (EOF(150))
        Line Input #150, Linha
        Print #151, Mid(Linha, 501)
    Wend
    Close #150
    Close #151
    '---------------------------------------------------------------------------------------------------
    Kill ArqTmp
    Kill ArqTmpSor
    '---------------------------------------------------------------------------------------------------
    Screen.MousePointer = 0
    '---------------------------------------------------------------------------------------------------
End Function
Function Sorting(ByVal ArqOrigem As String, ByVal ArqDestino As String, ByVal Chave As String, Optional ByVal Ordem = "Cres")
    '---------------------------------------------------------------------------------------------------
    '---------------------------------------- SINTAX ---------------------------------------------------
    '---------------------------------------------------------------------------------------------------
    'ArqOrigem = TxtCaminho + "Grrf.Tmp"
    'ArqDestino = TxtCaminho + "Grrf.Cla"
    'Sort64 ArqOrigem, ArqDestino, "K 361,375 378,388 376,377"
    'Sort64 ArqOrigem, ArqDestino, "K 361,375 378,388DES 376,377"
    '---------------------------------------------------------------------------------------------------
    Screen.MousePointer = vbHourglass
    '---------------------------------------------------------------------------------------------------
    Dim ChaveSeq  As String
    Dim Linha     As String
    Dim PosIni    As Integer
    Dim PosOk     As Integer
    '---------------------------------------------------------------------------------------------------
    Dim Ini(99) As Integer
    Dim Fim(99) As Integer
    Dim Des(99) As Boolean
    Chave = ReplaceAll(UCase(Chave) + " ", "  ", " ")
    PosOk = MOcor(Chave, ",")
    PosIni = 0
    For Looping = 1 To PosOk
        PosIni = InStr(PosIni + 1, Chave, " ")
        ChaveSeq = MOcor_Entre(Replace(Chave, " D", "D"), " ", " ", PosIni)
        If InStr(ChaveSeq, "D") <> 0 Then Des(Looping) = True
        Ini(Looping) = MVal(MLeft(ChaveSeq, ","))
        Fim(Looping) = MVal(MRight(ChaveSeq, ","))
    Next Looping
    '---------------------------------------------------------------------------------------------------
    ArqTmp = MLeft(ArqDestino, ".") + "~Tmp"
    ArqTmpSor = MLeft(ArqDestino, ".") + "~Tms"
    If ArquivExiste(ArqTmpSor) Then Kill ArqTmpSor
    '---------------------------------------------------------------------------------------------------
    Open ArqOrigem For Input As #150
    Open ArqTmp For Output As #151
    While Not (EOF(150))
        Line Input #150, Linha
        CpoChave = ""
        For Looping = 1 To PosOk
            If Des(Looping) = False Then
               CpoChave = CpoChave + Left(Mid(Linha, Ini(Looping), Fim(Looping) - Ini(Looping) + 1) + Space(Fim(Looping) - Ini(Looping) + 1), Fim(Looping) - Ini(Looping) + 1)
            Else
               CpoChave = CpoChave + Invert(Left(Mid(Linha, Ini(Looping), Fim(Looping) - Ini(Looping) + 1) + Space(Fim(Looping) - Ini(Looping) + 1), Fim(Looping) - Ini(Looping) + 1))
            End If
        Next Looping
        Print #151, MLeftSt(CpoChave, 500) + Linha
    Wend
    Close #150
    Close #151
    '---------------------------------------------------------------------------------------------------
    If Left(Ordem, 1) = "C" Then CmdExe = "F:\UTIL\SORT64.EXE " + ArqTmp + " -o " + ArqTmpSor + " -k 1,500 -V -b"
    If Left(Ordem, 1) = "D" Then CmdExe = "F:\UTIL\SORT64.EXE " + ArqTmp + " -o " + ArqTmpSor + " -k 1,500 -V -b -r"
    '---------------------------------------------------------------------------------------------------
    RetVal = Shell(CmdExe, vbHide)
    '---------------------------------------------------------------------------------------------------
    WhileArquivExiste (ArqTmpSor)
    Open ArqTmpSor For Input As #150
    Open ArqDestino For Output As #151
    While Not (EOF(150))
        Line Input #150, Linha
        Print #151, Mid(Linha, 501)
    Wend
    Close #150
    Close #151
    '---------------------------------------------------------------------------------------------------
    Kill ArqTmp
    Kill ArqTmpSor
    '---------------------------------------------------------------------------------------------------
    Screen.MousePointer = 0
    '---------------------------------------------------------------------------------------------------
End Function
Private Function Invert(ByVal Cpo As String) As String
    Invert = ""
    For Looping = 1 To Len(Cpo)
        Invert = Invert + Chr(255 - Asc(Mid(Cpo, Looping, 1)))
    Next Looping
End Function

