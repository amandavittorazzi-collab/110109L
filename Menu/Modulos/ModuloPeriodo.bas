Attribute VB_Name = "ModuloPeriodo"
Global PeriodoAnalise  As Integer
Global PeriodoInicial As String
Global PeriodoFinal   As String
Global PeriodoTipo(23) As String
Sub Periodo()
    If PeriodoAnalise > 2 Then
        PeriodoInicial = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
        PeriodoFinal = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    End If
    If PeriodoAnalise = 1 Then
        PeriodoInicial = "01/01/2000"
        PeriodoFinal = "31/12/2099"
    End If
    If PeriodoAnalise = 2 Then
        PeriodoInicial = "01/01/2000"
        PeriodoFinal = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    End If
    '*******************************************************'
    PeriodoTipo(1) = UCase("[01] - Todo período")
    PeriodoTipo(2) = UCase("[02] - Tudo até hoje")
    PeriodoTipo(3) = UCase("[03] - Mês atual")
    PeriodoTipo(4) = UCase("[04] - Mês anterior")
    PeriodoTipo(5) = UCase("[05] - 2 últimos meses")
    PeriodoTipo(6) = UCase("[06] - 3 últimos meses")
    PeriodoTipo(7) = UCase("[07] - 6 últimos meses")
    PeriodoTipo(8) = UCase("[08] - 12 últimos meses")
    PeriodoTipo(9) = UCase("[09] - 24 últimos meses")
    PeriodoTipo(10) = UCase("[10] - 36 últimos meses")
    PeriodoTipo(11) = UCase("[11] - próximo mês")
    PeriodoTipo(12) = UCase("[12] - 2 próximos meses")
    PeriodoTipo(13) = UCase("[13] - 3 próximos meses")
    PeriodoTipo(14) = UCase("[14] - 6 próximos meses")
    PeriodoTipo(15) = UCase("[15] - 12 próximos meses")
    PeriodoTipo(16) = UCase("[16] - 24 próximos meses")
    PeriodoTipo(17) = UCase("[17] - 36 próximos meses")
    PeriodoTipo(18) = UCase("[18] - Ano atual")
    PeriodoTipo(19) = UCase("[19] - Ano até hoje")
    PeriodoTipo(20) = UCase("[20] - Ano anterior")
    PeriodoTipo(21) = UCase("[21] - Próximo ano")
    PeriodoTipo(22) = UCase("[22] - Semana atual")
    PeriodoTipo(23) = UCase("[23] - Somente hoje")
    '*******************************************************
    MascTip = "99999999": MascCpo = PeriodoInicial: Mascara: PeriodoInicial = Trim(MascRet)
    If PeriodoInicial = "" Then Exit Sub
    If Len(PeriodoInicial) <= 6 Then
        If Right(PeriodoInicial, 2) < "30" Then
            PeriodoInicial = Left(PeriodoInicial, Len(PeriodoInicial) - 2) + "20" + Right(PeriodoInicial, 2)
        Else
            PeriodoInicial = Left(PeriodoInicial, Len(PeriodoInicial) - 2) + "19" + Right(PeriodoInicial, 2)
        End If
    End If
    '*******************************************************
    MascTip = "99999999": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = Trim(MascRet)
    If PeriodoFinal = "" Then Exit Sub
    If Len(PeriodoFinal) <= 6 Then
        If Right(PeriodoFinal, 2) < "30" Then
            PeriodoFinal = Left(PeriodoFinal, Len(PeriodoFinal) - 2) + "20" + Right(PeriodoFinal, 2)
        Else
            PeriodoFinal = Left(PeriodoFinal, Len(PeriodoFinal) - 2) + "19" + Right(PeriodoFinal, 2)
        End If
    End If
    '*******************************************************
    MascTip = "########": MascCpo = PeriodoInicial: Mascara: PeriodoInicial = Left(MascRet, 2) + "/" + Mid(MascRet, 3, 2) + "/" + Right(MascRet, 4)
    MascTip = "########": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = Left(MascRet, 2) + "/" + Mid(MascRet, 3, 2) + "/" + Right(MascRet, 4)
    '*******************************************************
    If PeriodoAnalise = 1 Then
        'TODO PERIODO
        MascTip = "##/##/####": MascCpo = PeriodoInicial: Mascara: PeriodoInicial = MascRet
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 2 Then
        'TUDO ATÉ HOJE
        MascTip = "##/##/####": MascCpo = PeriodoInicial: Mascara: PeriodoInicial = MascRet
        MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 3 Then
        'MÊS ATUAL
        PeriodoInicial = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
        PeriodoBase = PeriodoInicial
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 4 Then
        'MÊS ANTERIOR
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        PeriodoFinal = PeriodoInicial
        PeriodoBase = PeriodoInicial
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 5 Then
        'ULTIMOS  2 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 2
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 6 Then
        'ULTIMOS  3 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 3
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 7 Then
        'ULTIMOS  6 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 6
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 8 Then
        'ULTIMOS 12 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 12
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 9 Then
        'ULTIMOS 24 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 24
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 10 Then
        'ULTIMOS 36 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 36
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes - 1
            If Mes = 0 Then Mes = 12: Ano = Ano - 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 11 Then
        'PROXIMO    MES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    If PeriodoAnalise = 12 Then
        'PROXIMO  2 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 2
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    If PeriodoAnalise = 13 Then
        'PROXIMO  3 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes + 3
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    If PeriodoAnalise = 14 Then
        'PROXIMO  6 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 6
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    If PeriodoAnalise = 15 Then
        'PROXIMO 12 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 12
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    If PeriodoAnalise = 16 Then
        'PROXIMO 24 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 24
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 17 Then
        'PROXIMO 36 MESES
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 1
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoInicial = MascRet
        '-------------------------------------------------------
        Mes = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 3, 2)
        Ano = Mid(Format(CDate(TblWorkEmp("Data")), "DDMMYYYY"), 5, 4)
        For A = 1 To 36
            Mes = Mes + 1
            If Mes = 13 Then Mes = 1: Ano = Ano + 1
        Next A
        MascTip = "##": MascCpo = Mes: Mascara: Mes = MascRet
        MascTip = "####": MascCpo = Ano: Mascara: Ano = MascRet
        MascTip = "##/##/####": MascCpo = "01/" + Mes + "/" + Ano: Mascara: PeriodoBase = MascRet
        PeriodoFinal = PeriodoBase
        '-------------------------------------------------------
        For A = 1 To 31
            If Format(CDate(PeriodoBase) + A, "MMYY") <> Format(CDate(PeriodoBase), "MMYY") Then Exit For
            PeriodoFinal = Format(CDate(PeriodoBase) + A, "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 18 Then
        'ANO ATUAL
        PeriodoInicial = "01/01/" + Format(CDate(TblWorkEmp("Data")), "YYYY")
        PeriodoFinal = "31/12/" + Format(CDate(TblWorkEmp("Data")), "YYYY")
        MascTip = "##/##/####": MascCpo = PeriodoInicial: Mascara: PeriodoInicial = MascRet
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 19 Then
        'ANO ATÉ HOJE
        PeriodoInicial = "01/01/" + Format(CDate(TblWorkEmp("Data")), "YYYY")
        PeriodoFinal = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
        MascTip = "##/##/####": MascCpo = PeriodoInicial: Mascara: PeriodoInicial = MascRet
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 20 Then
        'ANO ANTERIOR
        PeriodoInicial = "01/01/" + CStr(Val(Format(CDate(TblWorkEmp("Data")), "YYYY")) - 1)
        PeriodoFinal = "31/12/" + CStr(Val(Format(CDate(TblWorkEmp("Data")), "YYYY")) - 1)
        MascTip = "##/##/####": MascCpo = PeriodoInicial: Mascara: PeriodoInicial = MascRet
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 21 Then
        'ANO PROXIMO
        PeriodoInicial = "01/01/" + CStr(Val(Format(CDate(TblWorkEmp("Data")), "YYYY")) + 1)
        PeriodoFinal = "31/12/" + CStr(Val(Format(CDate(TblWorkEmp("Data")), "YYYY")) + 1)
        MascTip = "##/##/####": MascCpo = PeriodoInicial: Mascara: PeriodoInicial = MascRet
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 22 Then
        'SEMANA ATUAL
        PeriodoFinal = CDate(TblWorkEmp("Data"))
        For A = 0 To 19
            DatSem = UCase(Left(Format(CDate(TblWorkEmp("Data")) - A, "Long Date"), 3))
            If DatSem = "SEG" Or DatSem = "MON" Then
               PeriodoInicial = Format(CDate(TblWorkEmp("Data")) - A, "DD/MM/YYYY")
               Exit For
            End If
        Next A
        MascTip = "##/##/####": MascCpo = PeriodoInicial: Mascara: PeriodoInicial = MascRet
        MascTip = "##/##/####": MascCpo = PeriodoFinal: Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If PeriodoAnalise = 23 Then
        'SOMENTE HOJE
        MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara: PeriodoInicial = MascRet
        MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara: PeriodoFinal = MascRet
    End If
    '*******************************************************
    If CDate(PeriodoInicial) > CDate(PeriodoFinal) Then PeriodoInicial = PeriodoFinal
End Sub
