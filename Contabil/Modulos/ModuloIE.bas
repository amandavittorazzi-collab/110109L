Attribute VB_Name = "ModuloIE"
Global IeUf As String
Global IeIns As String
Global IeInvalido As Boolean
Global IeInvalidoMens As Boolean
Sub ValidarIE()
    Dim Inscricao As String
    Dim InscricaoOk As String
    Dim Travado As Boolean
    Travado = False
    IeInvalido = True
    If Trim(IeIns) = "ISENTO" Then Exit Sub
    If InStr(IeIns, "ISE") <> 0 Then
       If IeInvalidoMens = True Then
                IeInvalido = False
                IeInvalidoMens = False
                Exit Sub
        End If
        MsgBox "OBRIGATÓRIO DIGITAR" + Chr(13) + Chr(13) + "     Isento", vbExclamation, "Atenção !!!"
        IeInvalido = False
        Exit Sub
    End If
    If Left(IeIns, 1) = "P" Then
       If IeUf <> "SP" Then
             If IeInvalidoMens = True Then
                IeInvalido = False
                IeInvalidoMens = False
                Exit Sub
             End If
             If Travado = False Then
                Msg = MsgBox("Inscrição Estadual Produtor valida somente para SP" + Chr(13) + Chr(13) + "Continuar mesmo sabendo da irregularidade ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
                If Msg = vbYes Then IeInvalido = True
                Exit Sub
             Else
                MsgBox "Inscrição Estadual Produtor valida somente para SP", vbExclamation, "Atenção !!!"
                IeInvalido = False
                Exit Sub
             End If
        End If
        CPOIE$ = IeIns
        GoSub IESPPro
        If Mid(IeIns, 12, 1) <> Mid(CPOIE$, 9, 1) Or Len(IeIns) <> 16 Then
           If IeInvalidoMens = True Then
                IeInvalido = False
                IeInvalidoMens = False
                Exit Sub
           End If
           IeInvalido = False
           Ms = "Inscrição Estadual Produtor invalida para o estado de " + IeUf + Chr(13) + Chr(13)
           Ms = Ms + "USE O FORMATO : P-12345678.1/123" + Chr(13) + Chr(13)
           If Travado = False Then
              Ms = Ms + "Continuar mesmo sabendo da irregularidade ???"
              Msg = MsgBox(Ms, vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
              If Msg = vbYes Then IeInvalido = True
           Else
               MsgBox Ms, vbExclamation, "Atenção !!!"
               IeInvalido = False
           End If
        End If
        Exit Sub
    End If
    IEB$ = ""
    For AIE = 1 To Len(IeIns)
        If Mid(IeIns, AIE, 1) >= "0" And Mid(IeIns, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IeIns, AIE, 1)
        End If
    Next AIE
    IeIns = IEB$
    If IeUf = "AM" Then
        CPOIE$ = IeIns
        GoSub IEAM
        If Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "BA" Then
        CPOIE$ = IeIns
        GoSub IEBA
        If Right(IeIns, 2) <> Right(CPOIE$, 2) Then IeInvalido = False
    End If
    If IeUf = "CE" Then
        CPOIE$ = IeIns
        GoSub IECE
        If Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "DF" Then
        CPOIE$ = IeIns
        GoSub IEDF
        If Left(IeIns, 2) <> "07" Or Right(IeIns, 2) <> Right(CPOIE$, 2) Then IeInvalido = False
    End If
    If IeUf = "ES" Then
        CPOIE$ = IeIns
        GoSub IEES
        If Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "GO" Then
        CPOIE$ = IeIns
        GoSub IEGO
        If Not (Left(IeIns, 2) = "10" Or Left(IeIns, 2) = "11" Or Left(IeIns, 2) = "15") And Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "MG" Then
        CPOIE$ = IeIns
        GoSub IEMG
        If Right(IeIns, 2) <> Right(CPOIE$, 2) Then IeInvalido = False
    End If
    If IeUf = "MA" Then
        CPOIE$ = IeIns
        GoSub IEMA
        If Left(IeIns, 2) <> "12" Or Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "MT" Then
        CPOIE$ = IeIns
        GoSub IEMT
        If Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "MS" Then
        CPOIE$ = IeIns
        GoSub IEMS
        If Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "PA" Then
        CPOIE$ = IeIns
        GoSub IEPA
        If Left(IeIns, 2) <> "15" Or Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "PR" Then
        CPOIE$ = IeIns
        GoSub IEPR
        If Right(IeIns, 2) <> Right(CPOIE$, 2) Then IeInvalido = False
    End If
    If IeUf = "RJ" Then
        CPOIE$ = IeIns
        GoSub IERJ
        If Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "RS" Then
        CPOIE$ = IeIns
        GoSub IERS
        If Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "SE" Then
        CPOIE$ = IeIns
        GoSub IESE
        If Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "SC" Then
        CPOIE$ = IeIns
        GoSub IESC
        If Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeUf = "SP" Then
        CPOIE$ = IeIns
        GoSub IESP
        If Mid(IeIns, 9, 1) <> Mid(CPOIE$, 9, 1) Or Right(IeIns, 1) <> Right(CPOIE$, 1) Then IeInvalido = False
    End If
    If IeInvalido = False Then
        If IeInvalidoMens = True Then
            IeInvalido = False
            IeInvalidoMens = False
            Exit Sub
        End If
          
       If Travado = False Then
           Msg = MsgBox("Inscrição Estadual invalida para o estado de " + IeUf + Chr(13) + Chr(13) + "Continuar mesmo sabendo da irregularidade ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
           If Msg = vbYes Then IeInvalido = True
       Else
           MsgBox "Inscrição Estadual Produtor valida somente para o estado de " + IeUf, vbExclamation, "Atenção !!!"
           IeInvalido = False
       End If
    End If
    Exit Sub
    
IEAM:
    IE$ = Inscricao
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(9, "0") + IEB$, 9), 8)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 11 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 8) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEBA:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Right(String(8, "0") + IEB$, 8)
    IEB$ = Left(IEB$, 6)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1
    Next AIE
    Dac = Int((10 - ((IeDac / 10) - Int(IeDac / 10)) * 10) + 0.5)
    IEB$ = IEB$ + Right(Str(Dac), 1)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1
    Next AIE
    DAC2 = Int((10 - ((IeDac / 10) - Int(IeDac / 10)) * 10) + 0.5)
    IEB$ = Left(IEB$, 6) + Right(Str(DAC2), 1) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IECE:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(9, "0") + IEB$, 9), 8)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 10 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 8) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEDF:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(13, "0") + IEB$, 13), 11)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 10 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 11) + Right(Str(Dac), 1)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 10 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 12) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEES:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(9, "0") + IEB$, 9), 8)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 10 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 8) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEGO:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(9, "0") + IEB$, 9), 8)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 12 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 8) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEMA:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(9, "0") + IEB$, 9), 8)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 10 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 8) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEMG:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Right(String(13, "0") + IEB$, 13)
    IEB$ = Left(IEB$, 3) + "0" + Mid(IEB$, 4, 8)
    IeDac = 0
    For AIE = 1 To Len(IEB$) Step 2
        DacStr = Right("0" + Mid(Str(Val(Mid(IEB$, AIE, 1))), 2), 2)
        IeDac = IeDac + Val(Left(DacStr, 1)) + Val(Right(DacStr, 1))
        DacStr = Right("0" + Mid(Str(Val(Mid(IEB$, AIE + 1, 1)) * 2), 2), 2)
        IeDac = IeDac + Val(Left(DacStr, 1)) + Val(Right(DacStr, 1))
    Next AIE
    IeDac = Int((10 - ((IeDac / 10) - Int(IeDac / 10)) * 10) + 0.5)
    IEB$ = Left(IEB$, 3) + Mid(IEB$, 5) + Right(Str(IeDac), 1)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 12 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = IEB$ + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEMS:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(9, "0") + IEB$, 9), 8)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 12 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 9) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEMT:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(10, "0") + IEB$, 10), 9)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 10 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 9) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEPA:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(9, "0") + IEB$, 9), 8)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 10 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 8) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IEPR:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(10, "0") + IEB$, 10), 8)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 8 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 8) + Right(Str(Dac), 1)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 8 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 9) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IERJ:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(8, "0") + IEB$, 8), 7)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 8 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 7) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IERS:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(10, "0") + IEB$, 10), 9)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 10 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 9) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IESC:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(9, "0") + IEB$, 9), 8)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 1 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 12 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 9) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IESE:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Left(Right(String(10, "0") + IEB$, 10), 9)
    IeDac = 0: Mul% = 2
    For AIE = Len(IEB$) To 2 Step -1
        IeDac = IeDac + Val(Mid(IEB$, AIE, 1)) * Mul%
        Mul% = Mul% + 1: If Mul% = 10 Then Mul% = 2
    Next AIE
    DACR = IeDac - Int(IeDac / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Dac = 0 Else Dac = DACV
    IEB$ = Left(IEB$, 9) + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IESP:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Right(String(12, "0") + IEB$, 12)
    IEBC$ = Left(IEB$, 8)
    IeDac = 0
    IeDac = IeDac + Val(Mid(IEBC$, 1, 1)) * 1
    IeDac = IeDac + Val(Mid(IEBC$, 2, 1)) * 3
    IeDac = IeDac + Val(Mid(IEBC$, 3, 1)) * 4
    IeDac = IeDac + Val(Mid(IEBC$, 4, 1)) * 5
    IeDac = IeDac + Val(Mid(IEBC$, 5, 1)) * 6
    IeDac = IeDac + Val(Mid(IEBC$, 6, 1)) * 7
    IeDac = IeDac + Val(Mid(IEBC$, 7, 1)) * 8
    IeDac = IeDac + Val(Mid(IEBC$, 8, 1)) * 10
    DACR = IeDac - Int(IeDac / 11) * 11
    If DACR = 10 Or DACR = 11 Then Dac = 0 Else Dac = DACR
    IEBC$ = IEBC$ + Right(Str(Dac), 1) + Mid(IEB$, 10, 2)
    IeDac = 0
    IeDac = IeDac + Val(Mid(IEBC$, 1, 1)) * 3
    IeDac = IeDac + Val(Mid(IEBC$, 2, 1)) * 2
    IeDac = IeDac + Val(Mid(IEBC$, 3, 1)) * 10
    IeDac = IeDac + Val(Mid(IEBC$, 4, 1)) * 9
    IeDac = IeDac + Val(Mid(IEBC$, 5, 1)) * 8
    IeDac = IeDac + Val(Mid(IEBC$, 6, 1)) * 7
    IeDac = IeDac + Val(Mid(IEBC$, 7, 1)) * 6
    IeDac = IeDac + Val(Mid(IEBC$, 8, 1)) * 5
    IeDac = IeDac + Val(Mid(IEBC$, 9, 1)) * 4
    IeDac = IeDac + Val(Mid(IEBC$, 10, 1)) * 3
    IeDac = IeDac + Val(Mid(IEBC$, 11, 1)) * 2
    DACR = IeDac - Int(IeDac / 11) * 11
    If DACR = 10 Or DACR = 11 Then Dac = 0 Else Dac = DACR
    IEB$ = IEBC$ + Right(Str(Dac), 1)
    CPOIE$ = IEB$
    Return
IESPPro:
    IE$ = CPOIE$
    IEB$ = ""
    For AIE = 1 To Len(IE$)
        If Mid(IE$, AIE, 1) >= "0" And Mid(IE$, AIE, 1) <= "9" Then
            IEB$ = IEB$ + Mid(IE$, AIE, 1)
        End If
    Next AIE
    IEB$ = Right(String(12, "0") + IEB$, 12)
    IEBC$ = Left(IEB$, 8)
    IeDac = 0
    IeDac = IeDac + Val(Mid(IEBC$, 1, 1)) * 1
    IeDac = IeDac + Val(Mid(IEBC$, 2, 1)) * 3
    IeDac = IeDac + Val(Mid(IEBC$, 3, 1)) * 4
    IeDac = IeDac + Val(Mid(IEBC$, 4, 1)) * 5
    IeDac = IeDac + Val(Mid(IEBC$, 5, 1)) * 6
    IeDac = IeDac + Val(Mid(IEBC$, 6, 1)) * 7
    IeDac = IeDac + Val(Mid(IEBC$, 7, 1)) * 8
    IeDac = IeDac + Val(Mid(IEBC$, 8, 1)) * 10
    DACR = IeDac - Int(IeDac / 11) * 11
    If DACR = 10 Or DACR = 11 Then Dac = 0 Else Dac = DACR
    IEBC$ = Left(IEB$, 8) + Right(Str(Dac), 1) + Mid(IEB$, 10, 3)
    CPOIE$ = IEBC$
    Return
End Sub

