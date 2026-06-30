Attribute VB_Name = "ModuloCgc"
Global Cgc As String
Global GetCgcCpf$
Global TipCgc%
Global CgcAux$
Global DacCgc
Global InvCgcCpf As Boolean
Global MsgInvCgcCpf As Boolean
Global CnpjInvalidoMens As Boolean
Sub ValidarCgcCpf()
    'CNPJ    CPF:TipCgc%=1     CNPJ:TipCgc% = 2
    Cgc = GetCgcCpf$
    If Int(MVal(Right(Cgc, 6)) / 100) > 1000 Then GoTo 100
    '************************** TESTANDO CNPJ ******************************
    MascTip = "##############": MascCpo = Cgc: Mascara: Cgc = Trim(MascRet)
    TipCgc% = 2: TesteCgc
    If DacCgc = Right(RTrim(GetCgcCpf$), 2) Then
       GetCgcCpf$ = Mid(CgcAux$, 1, 2) + "." + Mid(CgcAux$, 3, 3) + "." + Mid(CgcAux$, 6, 3) + "/" + Mid(CgcAux$, 9, 4) + "-" + Mid(CgcAux$, 13, 2)
       GoTo 1000
    End If
100
    '************************** TESTANDO CPF ******************************
    MascTip = "##############": MascCpo = Cgc: Mascara: Cgc = Mid(Trim(MascRet), 4)
    TipCgc% = 1: TesteCgc
    If DacCgc = Right(RTrim(GetCgcCpf$), 2) Then
        GetCgcCpf$ = Mid(CgcAux$, 4, 3) + "." + Mid(CgcAux$, 7, 3) + "." + Mid(CgcAux$, 10, 3) + "-" + Mid(CgcAux$, 13, 2)
        GoTo 1000
    End If
    '*****************************************************************
    InvCgcCpf = True
    If MsgInvCgcCpf = False Then Exit Sub
    If CnpjInvalidoMens = True Then
       InvCgcCpf = True
       CnpjInvalidoMens = False
       Exit Sub
    End If
    Msg = "CNPJ/CPF Invalido!!!"
    MsgBox Msg, vbExclamation, "Atenção !!!"
    Exit Sub
    '*****************************************************************
1000
    InvCgcCpf = False
End Sub
Sub TesteCgc()
    'CNPJ    CPF:TipCgc%=1     CNPJ:TipCgc% = 2
    ROTCgc = ""
    For ADAC% = 1 To Len(Cgc)
        If Mid(Cgc, ADAC%, 1) >= "0" And Mid(Cgc, ADAC%, 1) <= "9" Then
            ROTCgc = ROTCgc + Mid(Cgc, ADAC%, 1)
        End If
    Next ADAC%
    CgcAux$ = Right("00000000000000" + ROTCgc, 14)
    Dac! = 0
    Ordem$ = "6543298765432"
    For ADAC% = 1 To 12
        If TipCgc% = 1 Then
            BMUL% = 14 - ADAC%
        Else
            BMUL% = Val(Mid(Ordem$, ADAC% + 1, 1))
        End If
        Dac! = Dac! + Val(Mid(CgcAux$, ADAC%, 1)) * BMUL%
    Next
    Resto% = Dac! Mod 11
    If Resto% = 0 Or Resto% = 1 Then
        PRIDIG% = 0
    Else
        PRIDIG% = 11 - Resto%
    End If
    Dac! = 0
    For ADAC% = 1 To 13
        If TipCgc% = 1 Then
            BMUL% = 15 - ADAC%
        Else
            BMUL% = Val(Mid(Ordem$, ADAC%, 1))
        End If
        Dac! = Dac! + Val(Mid(CgcAux$, ADAC%, 1)) * BMUL%
    Next
    Resto% = Dac! Mod 11
    If Resto% = 0 Or Resto% = 1 Then
        SEGDIG% = 0
    Else
        SEGDIG% = 11 - Resto%
    End If
    DacCgc = Right("0" + Mid(Str(PRIDIG%), 2, 1), 1)
    DacCgc = DacCgc + Right("0" + Mid(Str(SEGDIG%), 2, 1), 1)
End Sub
Public Function FormatCnpjCpf(ByVal CnpjCpf As String) As String
    Cnpj = ""
    For A = 1 To Len(CnpjCpf)
        If Mid(CnpjCpf, A, 1) >= "0" And Mid(CnpjCpf, A, 1) <= "9" Then
            Cnpj = Cnpj + Mid(CnpjCpf, A, 1)
        End If
    Next A
    Cnpj = Right(String(14, "0") + Cnpj, 14)
    CnpjOK = Mid(Cnpj, 1, 2) + "." + Mid(Cnpj, 3, 3) + "." + Mid(Cnpj, 6, 3) + "/" + Mid(Cnpj, 9, 4) + "-" + Mid(Cnpj, 13, 2)
    GetCgcCpf = Cnpj
    MsgInvCgcCpf = False
    ValidarCgcCpf
    FormatCnpjCpf = GetCgcCpf$
End Function

