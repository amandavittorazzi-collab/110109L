Attribute VB_Name = "Modulo_Mascara"
Dim MascDec  As Integer
Dim MascTem As String
Dim MascVar(99) As String
Dim MascVir As Integer
Global CodDac As String
Global MTexto_Lin(99) As String
Global MascCpo As String
Global MascMsg As String
Global MascRet As String
Global MascRetSql As String
Global MascTip As String
Global MascUsing As String
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Function SqlDos(ByVal ColunaTab As String) As String
SqlDos = "TRANSLATE(" + ColunaTab + ", 'ÀÁÁÃÄÇÈÉÊËÌÍÎÏÒÓÔÕÖÙÚÛÜ&º', 'AAAAACEEEEIIIIOOOOOUUUUE.')"
End Function
Public Function MTrimCpoFull(ByVal Cpo As String) As String
CpoTmp = ""
For LoopMChrDos = 1 To Len(Cpo)
If (Mid(Cpo, LoopMChrDos, 1) >= "!" And Mid(Cpo, LoopMChrDos, 1) <= "@") Or (Mid(Cpo, LoopMChrDos, 1) >= "A" And Mid(Cpo, LoopMChrDos, 1) <= "Z") Or (Mid(Cpo, LoopMChrDos, 1) >= "a" And Mid(Cpo, LoopMChrDos, 1) <= "z") Then
CpoTmp = CpoTmp + Mid(Cpo, LoopMChrDos, 1)
Else
CpoTmp = CpoTmp + " "
End If
Next LoopMChrDos
MTrimCpoFull = Trim(CpoTmp)
End Function
Public Sub CalcDac()
CodDac = FuncoesMascaraBibl000.Mod_CalcDac(CodDac)
End Sub
Public Function ViewPdf(ByVal Nome As String)
A = A
End Function
Public Function DecToBase(ByVal NumDecimal As Double, Base As Double) As String
DecToBase = FuncoesMascaraBibl000.Mod_DecToBase(NumDecimal, Base)
End Function
Public Function DecToBaseRet(ByVal Numero As String, Base As Double) As Double
DecToBaseRet = FuncoesMascaraBibl000.Mod_DecToBaseRet(Numero, Base)
End Function
Public Sub Mascara()
Call FuncoesMascaraBibl000.Mod_Mascara(MascTip, MascCpo, MascRet, MascRetSql)
End Sub
Public Function MascDecimaisFormat(ByVal Mascara As String, ByVal Decimais As Integer) As String
MascDecimaisFormat = FuncoesMascaraBibl000.Mod_MascDecimaisFormat(Mascara, Decimais)
End Function
Public Function MCalcDac(ByVal Codigo As String, Optional ByVal Dac As Boolean = False) As String
MCalcDac = FuncoesMascaraBibl000.Mod_MCalcDac(Codigo, Dac)
End Function
Public Function MCeil(Valor As Double) As Long
MCeil = FuncoesMascaraBibl000.Mod_MCeil(Valor)
End Function
Public Function MCenterSt(Cpo As Variant, Tamanho As Variant) As String
' MCenterSt = Left(Space(Tamanho / 2) + Cpo + Space(Tamanho / 2), Tamanho)
If Tamanho < 0 Then
MCenterSt = Cpo
Else
MCenterSt = FuncoesMascaraBibl000.Mod_MCenterSt(Cpo, Tamanho)
End If
End Function
Public Function MChars(ByVal Cpo As String, Chars As String) As Boolean
MChars = FuncoesMascaraBibl000.Mod_MChars(Cpo, Chars)
End Function
Public Function MChr(ByVal Cpo As String, Optional CharNumber As String) As Boolean
MChr = FuncoesMascaraBibl000.Mod_MChr(Cpo, CharNumber)
End Function
Public Function MChrFiltro(ByVal Cpo As String, ByVal LetraIni As String, ByVal LetraFin As String, Optional ByVal Cadeia As String = "", Optional ByVal SubstituiPorEspaco As Boolean = True) As String
CpoTmp = ""
For LoopMChrFiltro = 1 To Len(Cpo)
If (Mid(Cpo, LoopMChrFiltro, 1) >= LetraIni And Mid(Cpo, LoopMChrFiltro, 1) <= LetraFin) Or InStr(Cadeia, Mid(Cpo, LoopMChrFiltro, 1)) <> 0 Then
CpoTmp = CpoTmp + Mid(Cpo, LoopMChrFiltro, 1)
Else
If SubstituiPorEspaco = True Then
CpoTmp = CpoTmp + " "
Else
CpoTmp = CpoTmp + ""
End If
End If
Next LoopMChrFiltro
MChrFiltro = CpoTmp
End Function
Public Function MChrDos(ByVal Cpo As String, Optional LetrasNum_False As Boolean = False) As String
Cpo = Replace(Cpo, "'", "ASPASSIMPLESASPAS")
Cpo = Replace(Cpo, "´", "ACENTOAGUDO")
CpoDos = FuncoesMascaraBibl000.Mod_MChrDos(Cpo, LetrasNum_False)
CpoDos = Replace(CpoDos, "ASPASSIMPLESASPAS", "´")
MChrDos = Replace(CpoDos, "ACENTOAGUDO", "´")
End Function
Public Function MChrStr(Cpo) As String
MChrStr = FuncoesMascaraBibl000.Mod_MChrStr(Cpo)
End Function
Public Function MCnpjCpf(ByVal CnpjCpf As String) As String
MCnpjCpf = FuncoesMascaraBibl000.Mod_MCnpjCpf(CnpjCpf)
End Function
Public Function MDataAntRev(ByVal Data As String) As String
MDataAntRev = FuncoesMascaraBibl000.Mod_MDataAnt(Data)
End Function
Public Function MDataAnt(ByVal Data As String, Optional ByVal Meses As Integer = 1, Optional ByVal Formato As String = "####") As String
If IsDate(Data) = True And Len(Data) > 5 Then
MesAno = Format(Data, "MM/YY")
Else
If Len(Data) <= 5 Then
MesAno = MFormat(Data, "##/##")
Else
MesAno = Mid(MFormat(Data, "##/##/##"), 4)
End If
End If
Mes = Left(MesAno, 2)
Ano = Right(MesAno, 2)
If Meses <> 0 Then
Mes = Mes - 1
If Mes = 0 Then Mes = 12: Ano = Ano - 1
MDataAnt = MFormat(Mes * 100 + Ano, "####")
If Meses > 1 Then
For LoopPrx = 2 To Meses
MDataAnt = MDataAnt(MDataAnt)
Next LoopPrx
End If
Else
MDataAnt = MFormat(Mes * 100 + Ano, "####")
End If
If Formato = "##/##" Then MDataAnt = Left(MDataAnt, 2) + "/" + Right(MDataAnt, 2)
If Formato = "##/####" Then
If Right(MDataAnt, 2) < "30" Then
MDataAnt = Left(MDataAnt, 2) + "/20" + Right(MDataAnt, 2)
Else
MDataAnt = Left(MDataAnt, 2) + "/19" + Right(MDataAnt, 2)
End If
End If
If Formato = "##/##/####" Then MDataAnt = MDataUlt(MDataAnt)
End Function
Public Function MDataAnterior(ByVal Data As String, ByVal Meses As Integer) As String
If Len(Data) = 4 Then Data = Left(Data, 2) + "/20" + Right(Data, 2)
If Len(Data) = 6 Then Data = Left(Data, 2) + "/" + Right(Data, 4)
MDataAnterior = Format(Data, "MMYY")
For ALoop = 1 To Meses
MDataAnterior = MDataAnt(MDataAnterior)
Next ALoop
End Function
Public Function MDataAtu(ByVal Data As String) As String
MDataAtu = FuncoesMascaraBibl000.Mod_MDataAtu(Data)
End Function
Public Function MDataExt(ByVal Data As String) As String
MDataExt = FuncoesMascaraBibl000.Mod_MDataExt(Data)
End Function
Public Function MDataPri(ByVal Data As String) As String
MDataPri = FuncoesMascaraBibl000.Mod_MDataPri(Data)
End Function
Public Function MDataPrx(ByVal Data As String, Optional ByVal Meses As Integer = 1, Optional ByVal Formato As String = "####") As String
If IsDate(Data) = True And Len(Data) > 5 Then
MesAno = Format(Data, "MM/YY")
Else
If Len(Data) <= 5 Then
MesAno = MFormat(Data, "##/##")
Else
If Mid(Data, 1, 2) >= "01" And Mid(Data, 1, 2) <= "12" And Mid(Data, 3, 2) = "20" Then
Data = "01" + Left(Data, 2) + Right(Data, 2)
End If
MesAno = Mid(MFormat(Data, "##/##/##"), 4)
End If
End If
Mes = Left(MesAno, 2)
Ano = Right(MesAno, 2)
If Meses <> 0 Then
Mes = Mes + 1
If Mes = 13 Then Mes = 1: Ano = Ano + 1
MDataPrx = MFormat(Mes * 100 + Ano, "####")
If Meses > 1 Then
For LoopPrx = 2 To Meses
MDataPrx = MDataPrx(MDataPrx)
Next LoopPrx
End If
Else
MDataPrx = MFormat(Mes * 100 + Ano, "####")
End If
If Formato = "##/##" Then MDataPrx = Left(MDataPrx, 2) + "/" + Right(MDataPrx, 2)
If Formato = "##/####" Then
If Right(MDataPrx, 2) < "30" Then
MDataPrx = Left(MDataPrx, 2) + "/20" + Right(MDataPrx, 2)
Else
MDataPrx = Left(MDataPrx, 2) + "/19" + Right(MDataPrx, 2)
End If
End If
If Formato = "##/##/####" Then MDataPrx = MDataUlt(MDataPrx)
End Function
Public Function MDataMesAnt(ByVal Data As String, Optional ByVal Meses As Integer = 1) As String
Dim DiaRef As String
Dim MesRef As String
Dim UltRef As String
DiaRef = Left(Data, 2)
MesRef = MDataAnt(Data, Meses, "##/####")
UltRef = Left(MDataUlt(MesRef), 2)
If DiaRef > UltRef Then DiaRef = UltRef
MDataMesAnt = DiaRef + "/" + MesRef
End Function
Public Function MDataMesPrx(ByVal Data As String, Optional ByVal Meses As Integer = 1) As String
Dim DiaRef As String
Dim MesRef As String
Dim UltRef As String
DiaRef = Left(Data, 2)
MesRef = MDataPrx(Data, Meses, "##/####")
UltRef = Left(MDataUlt(MesRef), 2)
If DiaRef > UltRef Then DiaRef = UltRef
MDataMesPrx = DiaRef + "/" + MesRef
End Function
Public Function MDataDif(ByVal MesAnoIni As String, ByVal MesAnoFin As String) As Integer
If MOcor(MesAnoIni, "/") = 2 Or Len(MesAnoIni) >= 6 Then
MDataDif = (CDate(MesAnoFin) - CDate(MesAnoIni) + 1) \ 30
Exit Function
End If
'****************************************************************************************************************************
If Left(MesAnoIni, 2) < "01" Or Left(MesAnoIni, 2) > "12" Then
MDataDif = 0
Exit Function
End If
'****************************************************************************************************************************
MesIni = Left(MesAnoIni, 2)
'****************************************************************************************************************************
If Left(MesAnoFin, 2) < "01" Or Left(MesAnoFin, 2) > "12" Then
MDataDif = 0
Exit Function
End If
'****************************************************************************************************************************
MesFim = Left(MesAnoFin, 2)
'****************************************************************************************************************************
If Len(MesAnoIni) = 4 Then
If Right(MesAnoIni, 2) < "30" Then
AnoIni = "20" + Right(MesAnoIni, 2)
Else
AnoIni = "19" + Right(MesAnoIni, 2)
End If
Else
AnoIni = Right(MesAnoIni, 4)
End If
'****************************************************************************************************************************
If Len(MesAnoFin) = 4 Then
If Right(MesAnoFin, 2) < "30" Then
AnoFin = "20" + Right(MesAnoFin, 2)
Else
AnoFin = "19" + Right(MesAnoFin, 2)
End If
Else
AnoFin = Right(MesAnoFin, 4)
End If
'****************************************************************************************************************************
Meses = 0
'****************************************************************************************************************************
MesAnoBase = MesIni + "/" + AnoIni
While Not (MDataInv(MesAnoBase) > MDataInv(MesFim + "/" + AnoFin))
MesAnoBase = MDataPrx(MesAnoBase, 1, "##/####")
Meses = Meses + 1
Wend
'****************************************************************************************************************************
MDataDif = Meses
'****************************************************************************************************************************
End Function
Public Function MDataSem(ByVal Data As Date) As String
MDataSem = FuncoesMascaraBibl000.Mod_MDataSem(Data)
End Function
Public Function MDataUtil(ByVal Data As Date, Optional EmpAnalise As String = "01") As Date
MDataUtil = FuncoesMascaraBibl000.Mod_MDataUtil(Data, EmpAnalise)
End Function
Public Function MDataInv(ByVal Data As String) As String
If Len(Data) = 4 Then MDataInv = Mid(Data, 3, 2) + Mid(Data, 1, 2): Exit Function
If Len(Data) = 5 And Mid(Data, 3, 1) = "/" Then MDataInv = Mid(Data, 4, 2) + "/" + Mid(Data, 1, 2): Exit Function
If Len(Data) = 6 And Not (Mid(Data, 3, 2) = "19" Or Mid(Data, 3, 2) = "20") Then MDataInv = Mid(Data, 5, 2) + Mid(Data, 3, 2) + Mid(Data, 1, 2): Exit Function
If Len(Data) = 6 And (Mid(Data, 3, 2) = "19" Or Mid(Data, 3, 2) = "20") Then MDataInv = Mid(Data, 3, 4) + Mid(Data, 1, 2): Exit Function
If Len(Data) = 7 And Mid(Data, 3, 1) = "/" Then MDataInv = Mid(Data, 4, 4) + "/" + Mid(Data, 1, 2): Exit Function
If Len(Data) = 8 Then MDataInv = Mid(Data, 5, 4) + Mid(Data, 3, 2) + Mid(Data, 1, 2): Exit Function
If Len(Data) = 10 Then MDataInv = Mid(Data, 7, 4) + "/" + Mid(Data, 4, 2) + "/" + Mid(Data, 1, 2): Exit Function
End Function
Public Function MDataUlt(ByVal Data As String) As String
MDataUlt = FuncoesMascaraBibl000.Mod_MDataUlt(Data)
End Function
Public Function MDC(ByVal Valor As Double) As String
MDC = FuncoesMascaraBibl000.Mod_MDC(Valor)
End Function
Public Function MDec(Valor As Double) As String
MDec = FuncoesMascaraBibl000.Mod_MDec(Valor)
End Function
Public Function MascDecimais(Valor As Double, TamanhoRetorno As Integer, MinCasas As Integer, MaxCasas As Integer, DivisaoMilhar As Boolean) As String
MascDecimais = FuncoesMascaraBibl000.Mod_MascDecimais(Valor, TamanhoRetorno, MinCasas, MaxCasas, DivisaoMilhar)
End Function
Public Function MDisp(ByVal Texto As String, ByVal MaxCol As Integer) As String
MDisp = FuncoesMascaraBibl000.Mod_MDisp(Texto, MaxCol)
End Function
Public Function MEanDac(ByVal Ean) As String
MEanDac = FuncoesMascaraBibl000.Mod_MEanDac(Ean)
End Function
Public Function MFormat(ByVal Valor As Variant, ByVal Formato As String) As String
'*****************************************************************************************************************************
If Formato = "##/##/####" And Left(Right(Valor, 4), 2) = "20" Then
MFormat = FuncoesMascaraBibl000.Mod_MFormat(Valor, Formato)
MFormat = Left(MFormat, Len(MFormat) - 4) + Right(Valor, 4)
Else
MFormat = FuncoesMascaraBibl000.Mod_MFormat(Valor, Formato)
End If
'*****************************************************************************************************************************
End Function
Public Function MFormatDH(ByVal Valor As Variant, ByVal Formato As String, Mensagem As Boolean) As String
MFormatDH = FuncoesMascaraBibl000.Mod_MFormatDH(Valor, Formato, Mensagem)
End Function
Public Function MFormatQtd(ByVal CodProd As String, ByVal Qtd As String, Optional ByVal DispUn As Boolean = False, Optional ByVal TamMasc As Integer = 12) As String
SqlTmp = " SELECT U.Codigo , U.Decimais" + Chr(13)
SqlTmp = SqlTmp + " FROM  CadProduto P,CadProdutoUnidade U" + Chr(13)
SqlTmp = SqlTmp + " WHERE P.Unidade = P.Unidade" + Chr(13)
SqlTmp = SqlTmp + " AND   P.Codigo = " + MSqlStr(CodProd) + Chr(13)
Set TblConsMFormatQtd = AbreTabela.SqlSELECT(SqlTmp)
If Not (TblConsMFormatQtd.EOF) Then
Decimais = TblConsMFormatQtd("Decimais")
Unidade = TblConsMFormatQtd("Codigo")
Else
Decimais = 0
Unidade = "un"
End If
Set TblConsMFormatQtd = Nothing
If DispUn = False Then
MFormatQtd = MFormat(MVal(Qtd), MascDecimaisFormat(String(TamMasc, "9"), Decimais))
Else
MFormatQtd = MFormat(MVal(Qtd), MascDecimaisFormat(String(TamMasc, "9"), Decimais)) + " " + Unidade
End If
End Function
Public Function MHorDec(ByVal Cpo As String) As Double
MHorDec = FuncoesMascaraBibl000.Mod_MHorDec(Cpo)
End Function
Public Function MHorHrs(ByVal Cpo As Double, Optional Zeros As Boolean = True) As String
MHorHrs = FuncoesMascaraBibl000.Mod_MHorHrs(Cpo, Zeros)
End Function
Public Function MHorMin(ByVal Cpo As String) As Double
MHorMin = FuncoesMascaraBibl000.Mod_MHorMin(Cpo)
End Function
Public Function MLeft(ByVal Texto, ByVal Separador, Optional ByVal Posicao As Integer = 1) As String
MLeft = FuncoesMascaraBibl000.Mod_MLeft(Texto, Separador, Posicao)
End Function
Public Function MLeftSt(Cpo As Variant, Tamanho As Variant) As String
MLeftSt = FuncoesMascaraBibl000.Mod_MLeftSt(Cpo, Tamanho)
End Function
Public Function MLimpaCpo(ByVal Cpo As String, Optional ByVal TamFinal As Integer, Optional ByVal Number As Boolean = False, Optional ByVal Faixa_Barra_Virgula As String, Optional ByVal ZerEsq_EspDir As String = "Z") As String
MLimpaCpo = FuncoesMascaraBibl000.Mod_MLimpaCpo(Cpo, TamFinal, Number, Faixa_Barra_Virgula, ZerEsq_EspDir)
End Function
Public Function MMax(Valor1 As Variant, Valor2 As Variant) As Variant
MMax = FuncoesMascaraBibl000.Mod_MMax(Valor1, Valor2)
End Function
Public Function MMin(Valor1 As Variant, Valor2 As Variant) As Variant
MMin = FuncoesMascaraBibl000.Mod_MMin(Valor1, Valor2)
End Function
Public Function MMsn(Cpo, NumLetrasMin) As String
MMsn = FuncoesMascaraBibl000.Mod_MMsn(Cpo, NumLetrasMin)
End Function
Public Function MNull(Cpo As Variant) As String
MNull = FuncoesMascaraBibl000.Mod_MNull(Cpo)
End Function
Public Function MOcor(Expressao, Busca) As Integer
MOcor = FuncoesMascaraBibl000.Mod_MOcor(Expressao, Busca)
End Function
Public Function MOcor_Busca(ByVal Expressao As String, ByVal Inicio As Integer, ByVal Separador As String) As String
MOcor_Busca = FuncoesMascaraBibl000.Mod_MOcor_Busca(Expressao, Inicio, Separador)
End Function
Public Function MOcor_Entre(ByVal Expressao, ByVal Abre, ByVal Fecha, Optional ByVal Inicio = 1) As String
MOcor_Entre = FuncoesMascaraBibl000.Mod_MOcor_Entre(Expressao, Abre, Fecha, Inicio)
End Function
Public Function MOcor_Pos(Expressao, Busca, Inicio) As Integer
MOcor_Pos = FuncoesMascaraBibl000.Mod_MOcor_Pos(Expressao, Busca, Inicio)
End Function
Public Function MRight(ByVal Texto, ByVal Separador, Optional ByVal Posicao As Integer = 1) As String
MRight = FuncoesMascaraBibl000.Mod_MRight(Texto, Separador, Posicao)
End Function
Public Function MRightSt(Cpo As Variant, Tamanho As Variant) As String
MRightSt = FuncoesMascaraBibl000.Mod_MRightSt(Cpo, Tamanho)
End Function
Public Function MSeparador(ByVal Expressao As String, ByVal Separador As String, ByVal Sequencia As Integer) As String
MSeparador = FuncoesMascaraBibl000.Mod_MSeparador(Expressao, Separador, Sequencia)
End Function
Public Function MSpace(ByVal Espacos As Integer) As String
MSpace = FuncoesMascaraBibl000.Mod_MSpace(Espacos)
End Function
Public Function MSpaceSt(Cpo As Variant, Tam As Variant) As String
MSpaceSt = FuncoesMascaraBibl000.Mod_MSpaceSt(Cpo, Tam)
End Function
Public Function MSqlDat(Cpo) As String
MSqlDat = FuncoesMascaraBibl000.Mod_MSqlDat(Cpo)
End Function
Public Function MSqlDatBt(DatIni, DatFim) As String
MSqlDatBt = FuncoesMascaraBibl000.Mod_MSqlDatBt(DatIni, DatFim)
End Function
Public Function MSqlNum(Cpo) As String
MSqlNum = FuncoesMascaraBibl000.Mod_MSqlNum(Cpo)
End Function
Public Function MSqlNumMdb(Cpo) As String
MSqlNumMdb = FuncoesMascaraBibl000.Mod_MSqlNumMdb(Cpo)
End Function
Public Function MSqlStr(Cpo) As String
Cpo = MNull(Cpo)
Cpo = Replace(Cpo, "'", "´")
MSqlStr = FuncoesMascaraBibl000.Mod_MSqlStr(Cpo)
End Function
Sub VerSql()
Open PastaLinner + "Sql.Txt" For Output As #150
Print #150, SQL
Close #150
ArqSql = Chr(34) + "C:\Program Files (x86)\OpenEditor\OpenEditor.exe" + Chr(34) + " " + PastaLinner + "Sql.TXT"
RetVal = Shell(ArqSql, vbNormalFocus)
End Sub
Public Function MSqlStrBt(CpoIni, CpoFim) As String
MSqlStrBt = FuncoesMascaraBibl000.Mod_MSqlStrBt(CpoIni, CpoFim)
End Function
Public Function MSqlStrMdb(Cpo) As String
MSqlStrMdb = FuncoesMascaraBibl000.Mod_MSqlStrMdb(Cpo)
End Function
Public Function MSqlVar(Cpo As String, Optional ByVal Decimais As Integer = 2) As String
MSqlVar = FuncoesMascaraBibl000.Mod_MSqlVar(Cpo, Decimais)
End Function
Public Function MStr(Cpo As Variant) As String
MStr = FuncoesMascaraBibl000.Mod_MStr(Cpo)
End Function
Public Function MTexto(ByVal Expressao As String, ByVal Tamanho As Integer, Optional ByVal LMD As String = "L", Optional ByVal Usar_MTexto_Lin As Boolean = False, Optional ByVal Inicio As Integer = 1, Optional ByVal Separador As String = " ") As String
MTexto = FuncoesMascaraBibl000.Mod_MTexto(Expressao, Tamanho, LMD, Usar_MTexto_Lin, Inicio, Separador)
End Function
Public Function MTimer(SegundosPercorrido As Double, RegValue As Double, RegMax As Double, PRT As String, HM As String) As String
MTimer = FuncoesMascaraBibl000.Mod_MTimer(SegundosPercorrido, RegValue, RegMax, PRT, HM)
End Function
Public Function MTrim(ByVal Cpo As String) As String
MTrim = FuncoesMascaraBibl000.Mod_MTrim(Cpo)
End Function
Public Function MTrimCpo(ByVal Cpo As String) As String
MTrimCpo = FuncoesMascaraBibl000.Mod_MTrimCpo(Cpo)
End Function
Public Function MTrimDos(ByVal Cpo As String) As String
MTrimDos = FuncoesMascaraBibl000.Mod_MTrimDos(Cpo)
End Function
Public Function MVal(Cpo As Variant) As Variant
MVal = FuncoesMascaraBibl000.Mod_MVal(Cpo)
End Function
Public Function MValido(ByVal Dado As Variant, ByVal Variaveis As String, Msn As Boolean) As Boolean
MValido = FuncoesMascaraBibl000.Mod_MValido(Dado, Variaveis, Msn)
End Function
Public Function MVersao(ByVal Max As Variant, ByVal Min As Variant, ByVal Rev As Variant) As String
Mod_MVersao = FuncoesMascaraBibl000.Mod_MVersao(Max, Min, Rev)
End Function
Public Function ReplaceAll(ByVal Texto As String, ByVal De As String, ByVal Para As String) As String
Dim TxtTmp As String
TxtTmp = Texto
If InStr(Para, De) = 0 Then
While Not (InStr(TxtTmp, De) = 0)
TxtTmp = Replace(TxtTmp, De, Para)
Wend
Else
TxtTmp = Replace(TxtTmp, De, Para)
End If
ReplaceAll = TxtTmp
End Function
Public Function ReplaceOnly(ByVal Texto As String, ByVal De As String, ByVal Para As String) As String
ReplaceOnly = FuncoesMascaraBibl000.Mod_ReplaceOnly(Texto, De, Para)
End Function
Public Function SWAP(X As Variant, Y As Variant) As String
SWAP = FuncoesMascaraBibl000.Mod_SWAP(X, Y)
End Function
Public Function Using(ByVal Mascara As String, ByVal Dados As String) As String
Using = FuncoesMascaraBibl000.Mod_Using(Mascara, Dados)
End Function
Public Function Verifica_Data(ByVal CData As String) As Boolean
Verifica_Data = FuncoesMascaraBibl000.Mod_Verifica_Data(CData)
End Function
Public Function MDecode(ByVal Cpo As Variant, ByVal CpoIgual As Variant, ByVal RetornoIgual As String, ByVal RetornoContrario As String) As Variant
If UCase(Cpo) = "NULL" Then Cpo = ""
If UCase(CpoIgual) = "NULL" Then CpoIgual = ""
If UCase(RetornoContrario) = "NULL" Then RetornoContrario = ""
If MNull(Cpo) = MNull(CpoIgual) Then
MDecode = MNull(RetornoIgual)
Else
MDecode = MNull(RetornoContrario)
End If
End Function
Public Function TradutorPG(ByVal SQL_PG As String)
' ajustar alter table CADEMPRESA add (EmpCertificado VARCHAR(2)); para alter table CADEMPRESA add EmpCertificado VARCHAR(2);
If UsuarioBanco <> "PG" Then TradutorPG = SQL_PG: Exit Function
'*****************************************************************************************************************************
Dim ALoop                                                                       As Integer
Dim BLoop                                                                       As Integer
Dim CLoop                                                                       As Integer
Dim ALoopCol                                                                    As Integer
Dim ALoopLin                                                                    As Integer
Dim ALoopPg                                                                     As Single
Dim ALoopSq                                                                     As Integer
Dim BLoopPg                                                                     As Single
Dim BLoopPgOk                                                                   As Boolean
Dim Par_Cont                                                                    As Integer
Dim Par_T_Cont(19)                                                              As Integer
Dim SQL_TMP                                                                     As String
Dim SQL_TMP0                                                                    As String
Dim SQL_TMPB(19, 19)                                                            As String
Dim SQL_TMPD(19, 19)                                                            As String
Dim SQL_TMPD_Col(19)                                                            As Integer
Dim SQL_TMPD_Lin(19)                                                            As Integer
Dim SQL_TMPX(19, 19)                                                            As String
Dim VarPg                                                                       As String
Dim Vir_Cont                                                                    As Integer
'*****************************************************************************************************************************
If InStr(SQL_PG, "@#$@") <> 0 Then
If InStr(SQL_PG, "SELECT COUNT(*) FROM ( @#$@") <> 0 Or InStr(SQL_PG, "SELECT COUNT(*) FROM (@#$@") <> 0 Then
SQL_PG = Replace(SQL_PG, "@#$@", "")
Else
SQL_PG = Replace(SQL_PG, "@#$@", "")
GoTo 5000
End If
End If
'*****************************************************************************************************************************
If InStr(SQL_PG, "@@") <> 0 Then
GoSub Elimina
End If
'*****************************************************************************************************************************
If InStr(SQL_PG, "ANALYZE TABLE") <> 0 Then
TradutorPG = ""
Exit Function
End If
'*****************************************************************************************************************************
'TRADUZIR
'*****************************************************************************************************************************
''' SELECT ROWNUM
'''SELECT
'''    row_number() OVER (ORDER BY 0) AS i
'''From contlancamento
'''where empresa = '01'
'''and data = '2021-09-24'
'*****************************************************************************************************************************
For ALoopPg = 1 To Len(SQL_PG)
VarPg = "AND": GoSub VarUcase
VarPg = "DECODE": GoSub VarUcase
VarPg = "DELETE": GoSub VarUcase
VarPg = "DUAL": GoSub VarUcase
VarPg = "FROM DUAL": GoSub VarUcase
VarPg = "FROM": GoSub VarUcase
VarPg = "INSTR": GoSub VarUcase
VarPg = "LPAD": GoSub VarUcase
VarPg = "MINUS": GoSub VarUcase
VarPg = "NOLOGGING": GoSub VarUcase
VarPg = "NUMBER": GoSub VarUcase
VarPg = "NVL": GoSub VarUcase
VarPg = "ROWNUM": GoSub VarUcase
VarPg = "RRRR": GoSub VarUcase
VarPg = "SUBSTR": GoSub VarUcase
VarPg = "TABLESPACE DADOS": GoSub VarUcase
VarPg = "TABLESPACE INDICES": GoSub VarUcase
VarPg = "TO_CHAR": GoSub VarUcase
VarPg = "TO_NUMBER": GoSub VarUcase
VarPg = "TRUNC": GoSub VarUcase
VarPg = "VARCHAR2": GoSub VarUcase
VarPg = "WHERE": GoSub VarUcase
Next ALoopPg
'*****************************************************************************************************************************
SQL_PG = ReplaceAll(SQL_PG, "COMPUTE STATISTICS", "")
SQL_PG = ReplaceAll(SQL_PG, "NOLOGGING", "")
SQL_PG = ReplaceAll(SQL_PG, "/*+ APPEND */", "")
'*****************************************************************************************************************************
SQL_PG = ReplaceAll(SQL_PG, "''", "NULL")
'*****************************************************************************************************************************
SQL_PG = ReplaceAll(SQL_PG, "  ROWNUM", " ROWNUM")
SQL_PG = ReplaceAll(SQL_PG, "DECODE (", "DECODE(")
SQL_PG = ReplaceAll(SQL_PG, "FROM (", "FROM(")
SQL_PG = ReplaceAll(SQL_PG, "INSTR (", "INSTR(")
SQL_PG = ReplaceAll(SQL_PG, "INSTR(", "POSITION(")
SQL_PG = ReplaceAll(SQL_PG, "LPAD (", "LPAD(")
SQL_PG = ReplaceAll(SQL_PG, "ROWNUM  ", "ROWNUM ")
SQL_PG = ReplaceAll(SQL_PG, "ROWNUM ", "ROWNUM")
SQL_PG = ReplaceAll(SQL_PG, "ROWNUM= ", "ROWNUM=")
SQL_PG = ReplaceAll(SQL_PG, "ROWNUM = ", "ROWNUM=")
SQL_PG = ReplaceAll(SQL_PG, "TO_CHAR (", "TO_CHAR(")
SQL_PG = ReplaceAll(SQL_PG, "TO_NUMBER (", "TO_NUMBER(")
SQL_PG = ReplaceAll(SQL_PG, "TRIM (", "TRIM(")
SQL_PG = ReplaceAll(SQL_PG, "TRUNC (", "TRUNC(")
SQL_PG = ReplaceAll(SQL_PG, "> =", ">=")
SQL_PG = ReplaceAll(SQL_PG, "< =", "<=")
'*****************************************************************************************************************************
SQL_PG = Replace(SQL_PG, CaminhoSistemaTerceiros + ".", "superus.")
'*****************************************************************************************************************************
SQL_PG = Replace(SQL_PG, "AND ROWNUM<=", "LIMIT ")
SQL_PG = Replace(SQL_PG, "AND ROWNUM=", "LIMIT ")
SQL_PG = Replace(SQL_PG, "AND ROWNUM>=", "LIMIT ")
SQL_PG = Replace(SQL_PG, "WHERE ROWNUM<=", "LIMIT ")
SQL_PG = Replace(SQL_PG, "WHERE ROWNUM=", "LIMIT ")
SQL_PG = Replace(SQL_PG, "WHERE ROWNUM>=", "LIMIT ")
SQL_PG = Replace(SQL_PG, "FROM DUAL", "")
SQL_PG = Replace(SQL_PG, "MINUS", "EXCEPT")
SQL_PG = Replace(SQL_PG, " NUMBER", " NUMERIC")
SQL_PG = Replace(SQL_PG, "NOLOGGING", "")
SQL_PG = Replace(SQL_PG, "NVL", "COALESCE")
SQL_PG = Replace(SQL_PG, "RRRR", "YYYY")
SQL_PG = Replace(SQL_PG, "TRUNC(SYSDATE)", "CURRENT_DATE")
SQL_PG = Replace(SQL_PG, "SYSDATE", "CURRENT_DATE")
SQL_PG = Replace(SQL_PG, "SUBSTR", "SUBSTRING")
SQL_PG = Replace(SQL_PG, "TABLESPACE DADOS", "")
SQL_PG = Replace(SQL_PG, "TABLESPACE INDICES", "")
'SQL_PG = Replace(SQL_PG, "TRUNC(", "(")
SQL_PG = Replace(SQL_PG, "VARCHAR2", "VARCHAR")
SQL_PG = Replace(SQL_PG, "ROWNUM", "ROWNUM ")
SQL_PG = Replace(SQL_PG, "ROWID", "CTID")
SQL_PG = Replace(SQL_PG, "INGING", "ING")
'*****************************************************************************************************************************
If InStr(SQL_PG, "DELETE") <> 0 Then
SQL_PG = ReplaceAll(SQL_PG, "DELETE", "DELETE")
SQL_PG = Replace(SQL_PG, "DELETE", "DELETE  FROM")
End If
'*****************************************************************************************************************************
If InStr(SQL_PG, "DECODE(") <> 0 Then
SQL_PG = ReplaceAll(SQL_PG, Chr(13), " ")
SQL_PG = ReplaceAll(SQL_PG, Chr(10), " ")
SQL_PG = ReplaceAll(SQL_PG, " (", "(")
'*************************************************************************************************************************
SQL_TMP = ""
'*************************************************************************************************************************
For ALoop = 0 To 9
For BLoop = 0 To 9
SQL_TMPB(ALoop, BLoop) = ""
SQL_TMPD(ALoop, BLoop) = ""
SQL_TMPX(ALoop, BLoop) = ""
Next BLoop
Par_T_Cont(ALoop) = 0
SQL_TMPD_Lin(ALoop) = 0
SQL_TMPD_Col(ALoop) = 0
Next ALoop
'*************************************************************************************************************************
ALoopCol = 0
ALoopLin = 0
ALoopSq = 0
'*************************************************************************************************************************
For ALoopPg = 1 To Len(SQL_PG)
If Mid(SQL_PG, ALoopPg, Len("DECODE(")) = "DECODE(" Then
ALoopCol = ALoopCol + 1
Par_T_Cont(ALoopCol) = Par_T_Cont(ALoopCol) + 1
ALoopPg = ALoopPg + Len("DECODE(")
For BLoopPg = 0 To ALoopCol
SQL_TMPX(ALoopLin, BLoopPg) = SQL_TMPX(ALoopLin, BLoopPg) + "DECODE("
Next BLoopPg
End If
If Mid(SQL_PG, ALoopPg, 1) = "(" Then Par_T_Cont(ALoopCol) = Par_T_Cont(ALoopCol) + 1
If Mid(SQL_PG, ALoopPg, 1) = ")" Then Par_T_Cont(ALoopCol) = Par_T_Cont(ALoopCol) - 1
For BLoopPg = 0 To ALoopCol
SQL_TMPX(ALoopLin, BLoopPg) = SQL_TMPX(ALoopLin, BLoopPg) + Mid(SQL_PG, ALoopPg, 1)
Next BLoopPg
If ALoopCol > 0 And Par_T_Cont(ALoopCol) = 0 Then ALoopCol = ALoopCol - 1: ALoopLin = ALoopLin + 1
Next ALoopPg
'*************************************************************************************************************************
For ALoop = 0 To 9
For BLoop = 0 To 9
If SQL_TMPX(ALoop, BLoop) <> "" Then
If SQL_TMPX(ALoop, BLoop) <> Replace(SQL_TMPX(ALoop, BLoop), SQL_TMPX(ALoop, BLoop + 1), "DECODE" + CStr(ALoop) + CStr(BLoop + 1)) Then
SQL_TMPD_Lin(ALoopSq) = ALoop
SQL_TMPD_Col(ALoopSq) = BLoop + 1
ALoopSq = ALoopSq + 1
SQL_TMPB(ALoop, BLoop) = Replace(SQL_TMPX(ALoop, BLoop), SQL_TMPX(ALoop, BLoop + 1), "DECODE" + CStr(ALoop) + CStr(BLoop + 1))
Else
SQL_TMPB(ALoop, BLoop) = SQL_TMPX(ALoop, BLoop)
End If
End If
Next BLoop
Next ALoop
'*************************************************************************************************************************
ALoopSq = ALoopSq - 1
'*************************************************************************************************************************
For ALoop = 0 To ALoopSq
SQL_TMP0 = SQL_TMPX(SQL_TMPD_Lin(ALoop), SQL_TMPD_Col(ALoop))
SQL_TMP = ""
Par_Cont = 0
Vir_Cont = 0
For BLoop = 1 To Len(SQL_TMP0)
If Mid(SQL_TMP0, BLoop, 1) = "(" Then Par_Cont = Par_Cont + 1
If Mid(SQL_TMP0, BLoop, 1) = ")" Then Par_Cont = Par_Cont - 1
If Par_Cont = 1 And Mid(SQL_TMP0, BLoop, 1) = "," Then
Vir_Cont = Vir_Cont + 1
If Vir_Cont = 1 Then SQL_TMP = Replace(Left(SQL_TMP0, BLoop - 1), "DECODE(", "(CASE WHEN "): CLoop = BLoop + 1
If Vir_Cont = 2 Then SQL_TMP = SQL_TMP + " = " + Mid(SQL_TMP0, CLoop, BLoop - CLoop): CLoop = BLoop + 1
If Vir_Cont = 3 Then SQL_TMP = SQL_TMP + " THEN  " + Mid(SQL_TMP0, CLoop, BLoop - CLoop): CLoop = BLoop + 1
End If
If Par_Cont = 0 And Vir_Cont = 3 Then SQL_TMP = SQL_TMP + " ELSE " + Mid(SQL_TMP0, CLoop, BLoop - CLoop) + " END)"
Next BLoop
SQL_TMPD(SQL_TMPD_Lin(ALoop), SQL_TMPD_Col(ALoop)) = SQL_TMP
Next ALoop
For ALoop = 0 To 9
For BLoop = 0 To 9
If InStr(SQL_TMPB(ALoop, BLoop), "DECODE") <> 0 Then
For CLoop = 0 To ALoopSq
SQL_TMPB(ALoop, BLoop) = Replace(SQL_TMPB(ALoop, BLoop), "DECODE" + CStr(SQL_TMPD_Lin(CLoop)) + CStr(SQL_TMPD_Col(CLoop)), SQL_TMPD(SQL_TMPD_Lin(CLoop), SQL_TMPD_Col(CLoop)))
Next CLoop
End If
Next BLoop
Next ALoop
'*************************************************************************************************************************
SQL_TMP = ""
For ALoop = 0 To 9
If SQL_TMPB(ALoop, 0) <> "" Then
SQL_TMP = SQL_TMP + SQL_TMPB(ALoop, 0)
End If
Next ALoop
'*************************************************************************************************************************
SQL_PG = SQL_TMP
'*************************************************************************************************************************
End If
'*****************************************************************************************************************************
If InStr(SQL_PG, "POSITION(") <> 0 Then
SQL_PG = ReplaceAll(SQL_PG, Chr(13), " ")
SQL_PG = ReplaceAll(SQL_PG, Chr(10), " ")
SQL_TMP = ""
For ALoopPg = 1 To Len(SQL_PG)
If Mid(SQL_PG, ALoopPg, Len("POSITION(")) = "POSITION(" Then
For BLoopPg = ALoopPg To Len(SQL_PG)
If Mid(SQL_PG, BLoopPg, 1) = "," Then
ALoopPg = BLoopPg
SQL_TMP = SQL_TMP + " IN "
Exit For
Else
ALoopPg = BLoopPg
SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
End If
Next BLoopPg
Else
SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
End If
Next ALoopPg
SQL_PG = Replace(SQL_TMP, MOcor_Entre(SQL_TMP, "POSITION(", ")"), MRight(MOcor_Entre(SQL_TMP, "POSITION(", ")"), "IN") + " IN " + MLeft(MOcor_Entre(SQL_TMP, "POSITION(", ")"), "IN"))
'*************************************************************************************************************************
End If
'*****************************************************************************************************************************
'If InStr(SQL_PG, "LPAD(") <> 0 Then
'SQL_PG = ReplaceAll(SQL_PG, Chr(13), " ")
'SQL_PG = ReplaceAll(SQL_PG, Chr(10), " ")
'SQL_TMP = ""
'Par_Cont = 0
'For ALoopPg = 1 To Len(SQL_PG)
'If Mid(SQL_PG, ALoopPg, Len("LPAD(")) = "LPAD(" Then
'SQL_TMP = SQL_TMP + "LPAD"
'ALoopPg = ALoopPg + Len("LPAD(")
'For BLoopPg = ALoopPg To Len(SQL_PG)
'If Mid(SQL_PG, BLoopPg, 1) = "(" Then Par_Cont = Par_Cont + 1
'If Mid(SQL_PG, BLoopPg, 1) = ")" Then Par_Cont = Par_Cont - 1
'If Par_Cont = 1 And Mid(SQL_PG, BLoopPg, 1) = "," Then
'ALoopPg = BLoopPg
'SQL_TMP = SQL_TMP + "::VARCHAR" + Mid(SQL_PG, ALoopPg, 1)
'Exit For
'Else
'ALoopPg = BLoopPg
'SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
'End If
'Next BLoopPg
'Else
'SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
'End If
'Next ALoopPg
'SQL_PG = SQL_TMP
'*****************************************************************************************************************************
'End If
'*****************************************************************************************************************************
If InStr(SQL_PG, "LPAD(") <> 0 Then
SQL_PG = ReplaceAll(SQL_PG, Chr(13), " ")
SQL_PG = ReplaceAll(SQL_PG, Chr(10), " ")
SQL_TMP = ""
For ALoopPg = 1 To Len(SQL_PG)
If Mid(SQL_PG, ALoopPg, Len("LPAD(")) = "LPAD(" Then
For BLoopPg = ALoopPg To Len(SQL_PG)
If Mid(SQL_PG, BLoopPg, 1) = "," Then
ALoopPg = BLoopPg
SQL_TMP = SQL_TMP + "::VARCHAR" + Mid(SQL_PG, ALoopPg, 1)
Exit For
Else
ALoopPg = BLoopPg
SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
End If
Next BLoopPg
Else
SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
End If
Next ALoopPg
SQL_PG = SQL_TMP
'*************************************************************************************************************************
End If
'*****************************************************************************************************************************
'If InStr(SQL_PG, "TO_CHAR(") <> 0 Then
'SQL_PG = ReplaceAll(SQL_PG, Chr(13), " ")
'SQL_PG = ReplaceAll(SQL_PG, Chr(10), " ")
'SQL_TMP = ""
'BLoopPgOk = False
'Par_Cont = 0
'For ALoopPg = 1 To Len(SQL_PG)
'If Mid(SQL_PG, ALoopPg, Len("TO_CHAR(")) = "TO_CHAR(" Then
'For BLoopPg = ALoopPg To Len(SQL_PG)
'ALoopPg = BLoopPg
'If Mid(SQL_PG, BLoopPg, 1) = "(" Then Par_Cont = Par_Cont + 1: BLoopPgOk = True
'If Mid(SQL_PG, BLoopPg, 1) = ")" Then Par_Cont = Par_Cont - 1
'If Par_Cont = 0 And BLoopPgOk = True Then
'SQL_TMP = SQL_TMP + ")" + Mid(SQL_PG, ALoopPg, 1)
'BLoopPgOk = False
'Exit For
'Else
'ALoopPg = BLoopPg
'SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
'End If
'Next BLoopPg
'Else
'SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
'End If
'Next ALoopPg
'SQL_PG = Replace(SQL_TMP, "TO_CHAR(", "TO_CHAR(TO_NUMBER(")
'*****************************************************************************************************************************
'    End If
'*****************************************************************************************************************************
If InStr(SQL_PG, "TO_NUMBER(") <> 0 Then
SQL_PG = ReplaceAll(SQL_PG, Chr(13), " ")
SQL_PG = ReplaceAll(SQL_PG, Chr(10), " ")
SQL_TMP = ""
BLoopPgOk = False
Par_Cont = 0
For ALoopPg = 1 To Len(SQL_PG)
If Mid(SQL_PG, ALoopPg, Len("TO_NUMBER(")) = "TO_NUMBER(" Then
For BLoopPg = ALoopPg To Len(SQL_PG)
ALoopPg = BLoopPg
If Mid(SQL_PG, BLoopPg, 1) = "(" Then Par_Cont = Par_Cont + 1: BLoopPgOk = True
If Mid(SQL_PG, BLoopPg, 1) = ")" Then Par_Cont = Par_Cont - 1
If Par_Cont = 0 And BLoopPgOk = True Then
SQL_TMP = SQL_TMP + ",'FM999999999999999999999999D0000'" + Mid(SQL_PG, ALoopPg, 1)
BLoopPgOk = False
Exit For
Else
ALoopPg = BLoopPg
SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
End If
Next BLoopPg
Else
SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
End If
Next ALoopPg
SQL_PG = SQL_TMP
'*************************************************************************************************************************
End If
'*****************************************************************************************************************************
'If InStr(SQL_PG, "TRIM(") <> 0 Then
'SQL_PG = ReplaceAll(SQL_PG, Chr(13), " ")
'SQL_PG = ReplaceAll(SQL_PG, Chr(10), " ")
'SQL_TMP = ""
'BLoopPgOk = False
'Par_Cont = 0
'For ALoopPg = 1 To Len(SQL_PG)
'If Mid(SQL_PG, ALoopPg, Len("TRIM(")) = "TRIM(" Then
'For BLoopPg = ALoopPg To Len(SQL_PG)
'ALoopPg = BLoopPg
'If Mid(SQL_PG, BLoopPg, 1) = "(" Then Par_Cont = Par_Cont + 1: BLoopPgOk = True
'If Mid(SQL_PG, BLoopPg, 1) = ")" Then Par_Cont = Par_Cont - 1
'If Par_Cont = 0 And BLoopPgOk = True Then
'SQL_TMP = SQL_TMP + ",NULL" + Mid(SQL_PG, ALoopPg, 1)
'BLoopPgOk = False
'Exit For
'Else
'ALoopPg = BLoopPg
'SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
'End If
'Next BLoopPg
'Else
'SQL_TMP = SQL_TMP + Mid(SQL_PG, ALoopPg, 1)
'End If
'Next ALoopPg
'SQL_PG = SQL_TMP
'*****************************************************************************************************************************
'End If
'*****************************************************************************************************************************
SQL_PG = Trim(SQL_PG)
'*****************************************************************************************************************************
If Left(SQL_PG, Len("SELECT COUNT(*) FROM(")) = "SELECT COUNT(*) FROM(" Then
SQL_PG = Trim(SQL_PG) + "APCOUNT"
End If
'*****************************************************************************************************************************
'********************************************* REPLACE ***********************************************************************
'*****************************************************************************************************************************
Pos = 1
'*****************************************************************************************************************************
4000
'*****************************************************************************************************************************
If InStr(Pos, SQL_PG, "REPLACE(") <> 0 Then
PosAbr = 0
PosFec = 0
PosStr = InStr(Pos, SQL_PG, "REPLACE(")
For ALoopPg = PosStr To Len(SQL_PG)
If Mid(SQL_PG, ALoopPg, 1) = "(" Then
PosAbr = PosAbr + 1
End If
If Mid(SQL_PG, ALoopPg, 1) = ")" Then
PosFec = PosFec + 1
End If
If PosAbr <> 0 And PosFec <> 0 And PosAbr = PosFec Then
Pos = PosStr + 1
PosNul = Mid(SQL_PG, PosStr, ALoopPg - PosStr)
PosRes = Replace(PosNul, "NULL", "''")
SQL_PG = Replace(SQL_PG, PosNul, PosRes)
GoTo 4000
End If
Next ALoopPg
'*************************************************************************************************************************
End If
5000
'*****************************************************************************************************************************
TradutorPG = SQL_PG
'*****************************************************************************************************************************
Exit Function
'*****************************************************************************************************************************
VarUcase:
If Mid(UCase(SQL_PG), ALoopPg, Len(VarPg)) = VarPg Then Mid(SQL_PG, ALoopPg, Len(VarPg)) = VarPg
Return
'*****************************************************************************************************************************
Elimina:
'*****************************************************************************************************************************
EliminadoOk = False
SQL_Eliminado = ""
For ALoop = 1 To Len(SQL_PG)
'*************************************************************************************************************************
If Mid(SQL_PG, ALoop, 2) = "@@" And EliminadoOk = True Then
ALoop = ALoop + 2
EliminadoOk = False
End If
'*************************************************************************************************************************
If EliminadoOk = True Then GoTo 10000
'*************************************************************************************************************************
If Mid(SQL_PG, ALoop, 2) = "@@" And EliminadoOk = False Then
EliminadoOk = True
GoTo 10000
End If
'*************************************************************************************************************************
SQL_Eliminado = SQL_Eliminado + Mid(SQL_PG, ALoop, 1)
'*************************************************************************************************************************
10000
'*************************************************************************************************************************
Next ALoop
'*****************************************************************************************************************************
SQL_PG = SQL_Eliminado
Return
'*****************************************************************************************************************************
End Function





