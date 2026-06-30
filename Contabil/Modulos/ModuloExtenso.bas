Attribute VB_Name = "ModuloExtenso"
    Global VrExtenso As String
    Global ExtensoRetorno(3) As String
    Global ExtensoPuro As String
    Dim ExtensoUnidade(19) As String
    Dim ExtensoDezena(9) As String
    Dim ExtensoCentena(9) As String
Sub Extenso()
    ExtensoPuro = "*****"
    ExtensoRetorno(1) = "*" + Left(String(100, "*"), 79)
    ExtensoRetorno(2) = "*" + Left(String(100, "*"), 79)
    ExtensoRetorno(3) = "*" + Left(String(100, "*"), 79)

    If MVal(VrExtenso) > 0 Then
        ExtensoUnidade(1) = "UM"
        ExtensoUnidade(2) = "DOIS"
        ExtensoUnidade(3) = "TRES"
        ExtensoUnidade(4) = "QUATRO"
        ExtensoUnidade(5) = "CINCO"
        ExtensoUnidade(6) = "SEIS"
        ExtensoUnidade(7) = "SETE"
        ExtensoUnidade(8) = "OITO"
        ExtensoUnidade(9) = "NOVE"
        ExtensoUnidade(10) = "DEZ"
        ExtensoUnidade(11) = "ONZE"
        ExtensoUnidade(12) = "DOZE"
        ExtensoUnidade(13) = "TREZE"
        ExtensoUnidade(14) = "QUATORZE"
        ExtensoUnidade(15) = "QUINZE"
        ExtensoUnidade(16) = "DEZESSEIS"
        ExtensoUnidade(17) = "DEZESSETE"
        ExtensoUnidade(18) = "DEZOITO"
        ExtensoUnidade(19) = "DEZENOVE"
        ExtensoDezena(1) = "DEZ"
        ExtensoDezena(2) = "VINTE"
        ExtensoDezena(3) = "TRINTA"
        ExtensoDezena(4) = "QUARENTA"
        ExtensoDezena(5) = "CINQUENTA"
        ExtensoDezena(6) = "SESSENTA"
        ExtensoDezena(7) = "SETENTA"
        ExtensoDezena(8) = "OITENTA"
        ExtensoDezena(9) = "NOVENTA"
        ExtensoCentena(1) = "CENTO"
        ExtensoCentena(2) = "DUZENTOS"
        ExtensoCentena(3) = "TREZENTOS"
        ExtensoCentena(4) = "QUATROCENTOS"
        ExtensoCentena(5) = "QUINHENTOS"
        ExtensoCentena(6) = "SEISCENTOS"
        ExtensoCentena(7) = "SETECENTOS"
        ExtensoCentena(8) = "OITOCENTOS"
        ExtensoCentena(9) = "NOVECENTOS"
        Extenso00
    End If
End Sub
Sub Extenso00()
    MascTip = "#########.##": MascCpo = VrExtenso: Mascara: ExtensoMascara$ = MascRet
    ExtensoValor$ = VrExtenso
    ExtensoFormato$ = "*"
    ExtensoConter% = 1
    ExtensoMascara$ = Replace(ExtensoMascara$, ".", "0")
    If Left(ExtensoMascara$, 3) = "000" Then GoTo Extenso01
    GoSub Extenso06
    ExtensoFormato$ = ExtensoFormato$ + " MILH"
    If Left(ExtensoMascara$, 3) = "001" Then ExtensoFormato$ = ExtensoFormato$ + "ÃO " Else ExtensoFormato$ = ExtensoFormato$ + "ÕES "
Extenso01:
    ExtensoConter% = 4
    If Mid(ExtensoMascara$, ExtensoConter%, 3) = "000" Then GoTo Extenso02
    GoSub Extenso06
    ExtensoFormato$ = ExtensoFormato$ + " MIL "
Extenso02:
    ExtensoConter% = 7
    If Mid(ExtensoMascara$, ExtensoConter%, 3) = "000" Then GoTo Extenso03
    If Left(ExtensoMascara$, 6) <> "000000" Then ExtensoFormato$ = ExtensoFormato$ + "E "
    GoSub Extenso06
Extenso03:
    If Left(ExtensoMascara$, 9) = "000000000" Then GoTo Extenso04
    If Mid(ExtensoMascara$, 4, 6) = "000000" Then ExtensoFormato$ = ExtensoFormato$ + "DE"
    If Left(ExtensoMascara$, 9) = "000000001" Then
        ExtensoFormato$ = ExtensoFormato$ + " REAL "
    Else
        ExtensoFormato$ = ExtensoFormato$ + " REAIS "
    End If
    If Right(ExtensoMascara$, 3) <> "000" Then ExtensoFormato$ = ExtensoFormato$ + "E "
Extenso04:
    ExtensoConter% = 10
    If Mid(ExtensoMascara$, ExtensoConter%, 3) = "000" Then GoTo Extenso05
    GoSub Extenso06
    If Right(ExtensoMascara$, 2) = "01" Then
       ExtensoFormato$ = ExtensoFormato$ + " CENTAVO "
    Else
       ExtensoFormato$ = ExtensoFormato$ + " CENTAVOS "
    End If
Extenso05:
    ExtensoFormato$ = ExtensoFormato$ + String(180 - Len(ExtensoFormato$), "*")
    GoTo Extenso13
Extenso06:
    ExtensoDecimal% = Val(Mid(ExtensoMascara$, ExtensoConter%, 1))
    If ExtensoDecimal% = 0 Then GoTo Extenso09
    If ExtensoDecimal% = 1 And Mid(ExtensoMascara$, ExtensoConter% + 1, 2) = "00" Then GoTo Extenso07 Else GoTo Extenso08
Extenso07:
    ExtensoFormato$ = ExtensoFormato$ + "CEM"
    Return
Extenso08:
    ExtensoFormato$ = ExtensoFormato$ + ExtensoCentena(ExtensoDecimal%)
Extenso09:
    ExtensoDecimal% = Val(Mid(ExtensoMascara$, ExtensoConter% + 1, 1))
    If ExtensoDecimal% = 0 Then GoTo Extenso12
    If ExtensoDecimal% = 1 Then GoTo Extenso10 Else GoTo Extenso11
Extenso10:
    ExtensoDecimal% = Val(Mid(ExtensoMascara$, ExtensoConter% + 1, 2))
    If Mid(ExtensoMascara$, ExtensoConter%, 1) <> "0" Then ExtensoFormato$ = ExtensoFormato$ + " E "
    ExtensoFormato$ = ExtensoFormato$ + ExtensoUnidade(ExtensoDecimal%)
    Return
Extenso11:
    If Mid(ExtensoMascara$, ExtensoConter%, 1) <> "0" Then ExtensoFormato$ = ExtensoFormato$ + " E "
    ExtensoFormato$ = ExtensoFormato$ + ExtensoDezena(ExtensoDecimal%)
Extenso12:
    ExtensoDecimal% = Val(Mid(ExtensoMascara$, ExtensoConter% + 2, 1))
    If ExtensoDecimal% = 0 Then Return
    If Mid(ExtensoMascara$, ExtensoConter%, 2) <> "00" Then ExtensoFormato$ = ExtensoFormato$ + " E "
    ExtensoFormato$ = ExtensoFormato$ + ExtensoUnidade(ExtensoDecimal%)
    Return
Extenso13:
    ExtensoTaMFormato% = 65
    For ExtensoConter% = 65 To Len(ExtensoFormato$)
        If Mid(ExtensoFormato$, ExtensoConter%, 1) = " " Or Mid(ExtensoFormato$, ExtensoConter%, 1) = "*" Then ExtensoRetorno(1) = Mid(ExtensoFormato$, 1, ExtensoTaMFormato%): GoTo Extenso14
        ExtensoTaMFormato% = ExtensoTaMFormato% + 1
    Next ExtensoConter%
Extenso14:
    ExtensoTaMFormato% = 65
    For ExtensoConter2% = ExtensoConter% + 65 To Len(ExtensoFormato$)
        If Mid(ExtensoFormato$, ExtensoConter2%, 1) = " " Or Mid(ExtensoFormato$, ExtensoConter2%, 1) = "*" Then ExtensoRetorno(2) = Mid(ExtensoFormato$, ExtensoConter% + 1, ExtensoTaMFormato%): GoTo Extenso15
        ExtensoTaMFormato% = ExtensoTaMFormato% + 1
    Next ExtensoConter2%
Extenso15:
    ExtensoTaMFormato% = 65
    For ExtensoConter3% = ExtensoConter2% To Len(ExtensoFormato$)
        If Mid(ExtensoFormato$, ExtensoConter3%, 1) = " " Or Mid(ExtensoFormato$, ExtensoConter3%, 1) = "*" Then ExtensoRetorno(3) = Mid(ExtensoFormato$, ExtensoConter2% + 1, ExtensoTaMFormato%): GoTo Extenso16
        ExtensoTaMFormato% = ExtensoTaMFormato% + 1
    Next ExtensoConter3%
Extenso16:
    If Left(ExtensoFormato$, 4) = "* E " Then ExtensoFormato$ = "*" + Mid(ExtensoFormato$, 4)
    ExtensoFormato$ = Replace(ExtensoFormato$, "  ", " ")
    ExtensoFormato$ = Replace(ExtensoFormato$, " E E ", " E ")
    ExtensoPuro = Trim(Mid(ExtensoFormato$, 2, InStr(3, ExtensoFormato$, "*") - 2))
    
    For A = 1 To 3
        If Left(ExtensoRetorno(A), 4) = "* E " Then ExtensoRetorno(A) = "*" + Mid(ExtensoRetorno(A), 4)
        ExtensoRetorno(A) = Replace(ExtensoRetorno(A), "  ", " ")
        ExtensoRetorno(A) = Replace(ExtensoRetorno(A), " E E ", " E ")
    Next A
    
    ExtensoRetorno(1) = "*" + Left(ExtensoRetorno(1) + String(100, "*"), 79)
    ExtensoRetorno(2) = "*" + Left(ExtensoRetorno(2) + String(100, "*"), 79)
    ExtensoRetorno(3) = "*" + Left(ExtensoRetorno(3) + String(100, "*"), 79)
    ' ** SAIDA EM ExtensoRetorno(1) E ExtensoRetorno(2) E ExtensoRetorno(3)
End Sub

