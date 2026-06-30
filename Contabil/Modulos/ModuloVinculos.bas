Attribute VB_Name = "ModuloVinculos"
Global TabelaDestinatario As String
Global TabelaDestinatarioEntrega As String
Global TabelaDestinatarioAssociado As String
Global TabelaDestinatarioTipo As String
Global TabelaDestinatarioClasse As String
Global TabelaRecDocumento As String
Global TabelaCheDocumento As String
Global TabelaCartCondicao As String
Global TabelaCheDocumentoColEmp As String
Public Function Vinculo_ZFM(Optional ByVal Codigo As String, Optional ByVal Municipio_UF As String) As Boolean
    If Codigo = "00001" Or Municipio_UF = "GUAJARA MIRIM-RO" Then Vinculo_ZFM = True
    If Codigo = "00105" Or Municipio_UF = "BRASILEIA-AC" Then Vinculo_ZFM = True
    If Codigo = "00107" Or Municipio_UF = "CRUZEIRO DO SUL-AC" Then Vinculo_ZFM = True
    If Codigo = "00255" Or Municipio_UF = "MANAUS-AM" Then Vinculo_ZFM = True
    If Codigo = "00307" Or Municipio_UF = "BONFIM-RR" Then Vinculo_ZFM = True
    If Codigo = "00605" Or Municipio_UF = "MACAPA-AP" Then Vinculo_ZFM = True
    If Codigo = "00615" Or Municipio_UF = "SANTANA-AP" Then Vinculo_ZFM = True
    If Codigo = "09841" Or Municipio_UF = "PRESIDENTE FIGUEIREDO-AM" Then Vinculo_ZFM = True
    If Codigo = "09843" Or Municipio_UF = "RIO PRETO DA EVA-AM" Then Vinculo_ZFM = True
    If Codigo = "09847" Or Municipio_UF = "TABATINGA-AM" Then Vinculo_ZFM = True
    If Codigo = "99998" Or Municipio_UF = "EPITACIOLANDIA-AC" Then Vinculo_ZFM = True
    If Codigo = "00301" Or Municipio_UF = "BOA VISTA-RR" Then Vinculo_ZFM = True
    If Codigo = "99999" Or Municipio_UF = "PACARAIMA-RR" Then Vinculo_ZFM = True
End Function
Public Function Vinculo_ContLancamento(ByVal Data As Date)
    Dim MesAno As String
    '****************************************************************************************************************************
    MesAno = Format(Data, "MMYY")
    '****************************************************************************************************************************
    SQLEmpVinc = " SELECT * FROM  ContLancamentoAlterado" + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " AND   Alterado = " + MSqlStr(Alterado)
    Set TblCons = AbreTabela.SqlSELECT(SQLEmpVinc)
    If TblCons.EOF Then
       SQLEmpVinc = " INSERT INTO ContLancamentoAlterado (Empresa,Alterado) VALUES (" + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(MesAno) + ")"
       AbreTabela.SqlSELECT (SQLEmpVinc)
    End If
    Set TblCons = Nothing
End Function
Public Function Vinculo_RecChequeCnpj(ByVal CnpjCpf As String, ByVal Nome As String)
    Dim SQLVinc As String
    CnpjCpf = PFormat(CnpjCpf, "{##############}")
    Nome = MLeft(UCase(Nome), "CNPJ")
    Nome = MLeft(UCase(Nome), "CPF")
    Nome = Left(Trim(Nome), 35)
    If CnpjCpf = "00000000000000" Then
       Nome = "NÃO DEFINIDO"
    End If
    '****************************************************************************************************************************
    SQLVinc = " INSERT INTO RecChequeCnpj (CnpjCpf,Nome) VALUES (" + MSqlStr(CnpjCpf) + "," + MSqlStr(Nome) + ")"
    PSqlInsert (SQLVinc)
End Function
Sub GeraNomeTabelaDestinatario()
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        TabelaDestinatario = "CadDestinatario"
        TabelaDestinatarioEntrega = "CadDestinatarioEntrega"
        TabelaDestinatarioTipo = "CadDestinatarioTipo"
        TabelaDestinatarioClasse = "CadClasse"
        TabelaRecDocumento = "CartDocumento"
        TabelaCartCondicao = "VendaStatus"
        TabelaDestinatarioAssociado = "CadAssociado"
        TabelaCheDocumento = "CobDoc"
        TabelaCheDocumentoColEmp = "Loja"
        Exit Sub
    Else
        TabelaDestinatario = "CadCliente"
        TabelaDestinatarioEntrega = "CadClienteEntrega"
        TabelaDestinatarioTipo = "CadClienteTipo"
        TabelaDestinatarioClasse = "CadClasse"
        TabelaRecDocumento = "RecDocumento"
        TabelaCartCondicao = "VendaStatus"
        TabelaDestinatarioAssociado = "CadAssociado"
        TabelaCheDocumento = "RecCheque"
        TabelaCheDocumentoColEmp = "Empresa"
        Exit Sub
    End If
End Sub
Public Function Vinculo_Fav(ByVal Forms As Form, ByVal RW As String, ByVal Objeto As String, Optional ByVal Funcao As String = "", Optional ByVal Empresa As String = "") As String
    '****************************************************************************************************************************
    '********************************************* READ *************************************************************************
    '****************************************************************************************************************************
    ' Call Vinculo_Log(Me, "R", , TblWorkEmp("Empresa"))
    ' DescricaoTipoMovimento
    ' DescricaoBancoFin
    '****************************************************************************************************************************
    '********************************************* WRITE ************************************************************************
    '****************************************************************************************************************************
    ' Ms = "TipoMovimento=" + TxtTipoMovimento + ","
    ' Ms = Ms + "BancoFin=" + TxtBancoFin
    ' Call Vinculo_Log(Me, "W", Ms, TblWorkEmp("Empresa"))
    '****************************************************************************************************************************
    Dim ArqCtrl As Control
    Dim ArqVinc As String
    Dim ArqVincDados As String
    Dim Codigo As String
    Dim Dados As String
    '****************************************************************************************************************************
    ArqVinc = "F:\Integrado\" + CaminhoOracle + "\Log\" + Mid(CStr(Forms.Name), 4) + Empresa + ".Fav"
    '****************************************************************************************************************************
    If RW = "R" Then
        If ArquivExiste(ArqVinc) Then
            For Each ArqCtrl In Forms
                If UCase(ArqCtrl.Name) = UCase(MLeft(Objeto, ".")) Then
                    Open ArqVinc For Input As #100
                    While Not (EOF(100))
                        Line Input #100, ArqVincDad
                        Codigo = Left(ArqVincDad, 4)
                        Dados = Mid(ArqVincDad, 6)
                        If UCase(MLeft(Dados, "=")) = UCase(Objeto) Then
                            If UCase(MRight(Objeto, ".")) = UCase("AddItem") Then
                                ArqCtrl.AddItem (Left(MRight(Dados, "=") + Space(80), 80) + Codigo)
                            End If
                        End If
                    Wend
                    Close 100
                End If
                Next
                Exit Function
            End If
        Else
            Exit Function
        End If
End Function
Public Function Vinculo_Log(ByVal Forms As Form, Optional ByVal RW As String = "R", Optional ByVal Log As String = "", Optional ByVal Empresa As String = "") As String
    '****************************************************************************************************************************
    '********************************************* READ *************************************************************************
    '****************************************************************************************************************************
    ' Call Vinculo_Log(Me, "R", , TblWorkEmp("Empresa"))
    ' DescricaoTipoMovimento
    ' DescricaoBancoFin
    '****************************************************************************************************************************
    '********************************************* WRITE ************************************************************************
    '****************************************************************************************************************************
    ' Ms = "TipoMovimento=" + TxtTipoMovimento + ","
    ' Ms = Ms + "BancoFin=" + TxtBancoFin
    ' Call Vinculo_Log(Me, "W", Ms, TblWorkEmp("Empresa"))
    '****************************************************************************************************************************
    Dim ArqCtrl As Control
    Dim ArqVinc As String
    Dim ArqVincDados As String
    Dim ArqVincIni As Integer
    Dim ArqVincText As String
    '****************************************************************************************************************************
    ArqVinc = "F:\Integrado\" + CaminhoOracle + "\Log\" + Mid(CStr(Forms.Name), 4) + Empresa + ".Log"
    '****************************************************************************************************************************
    If RW = "R" Then
        If ArquivExiste(ArqVinc) Then
            Open ArqVinc For Input As #100
            While Not (EOF(100))
                Line Input #100, ArqVincDad
                ArqVincText = "Txt" + MLeft(ArqVincDad, "=")
                ArqVincDados = Trim(MRight(ArqVincDad, "="))
                For Each ArqCtrl In Forms
                    If UCase(ArqCtrl.Name) = UCase(ArqVincText) Then
                        ArqCtrl = ArqVincDados
                        Exit For
                    End If
                    Next
                Wend
                Close #100
                Exit Function
            End If
        Else
            Open ArqVinc For Output As #100
            ArqVincIni = 1
            While Not (InStr(ArqVincIni, Log, ",") = 0)
                ArqVincDad = MLeft(Mid(Log, ArqVincIni), ",")
                Print #100, ArqVincDad
                ArqVincIni = InStr(ArqVincIni, Log, ",") + 1
            Wend
            ArqVincDad = MLeft(Mid(Log, ArqVincIni), ",")
            Print #100, ArqVincDad
            ArqVincIni = InStr(ArqVincIni, Log, ",") + 1
            Close #100
            Exit Function
        End If
End Function
Public Function Vinculo_Ean(ByVal Ean As String, ByVal Ean13 As String) As String
    If Left(Ean, 8) = "00000002" And Right(Ean, 1) = "0" And Left(Ean13, 8) = "00000002" And Right(Ean13, 1) = "0" Then Vinculo_Ean = Ean: Exit Function
    If Left(Ean, 3) = "999" And Left(Ean13, 3) = "999" Then Vinculo_Ean = Ean: Exit Function
    If MVal(Ean) = 0 And MVal(Ean13) <> 0 Then Vinculo_Ean = Ean13: Exit Function
    If MVal(Ean) <> 0 And MVal(Ean13) = 0 Then Vinculo_Ean = Ean: Exit Function
    If MVal(Ean) <> 0 And Left(Ean13, 8) = "00000002" And Right(Ean13, 1) = "0" Then Vinculo_Ean = Ean: Exit Function
    If MVal(Ean13) <> 0 And Left(Ean, 8) = "00000002" And Right(Ean, 1) = "0" Then Vinculo_Ean = Ean13: Exit Function
    If MVal(Ean) <> 0 And MVal(Ean13) <> 0 And Left(Ean, 3) = "999" Then Vinculo_Ean = Ean13: Exit Function
    If MVal(Ean) <> 0 And MVal(Ean13) <> 0 And Left(Ean13, 3) = "999" Then Vinculo_Ean = Ean: Exit Function
    Vinculo_Ean = Ean: Exit Function
End Function
Public Function Vinculo_Empresa(ByVal EmpresaBase As String, ByVal EmpresaAtual As String) As Boolean
    Dim SQLEmpVinc As String
    SQLEmpVinc = " SELECT SUBSTR(Cnpj,1,10) AS  Cnpj FROM CadEmpresa" + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " WHERE" + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " Codigo IN (" + MSqlStr(EmpresaBase) + "," + MSqlStr(EmpresaAtual) + ")" + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " GROUP BY SUBSTR(Cnpj,1,10)" + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " HAVING COUNT(*) > 1"
    Set TblConsEmpVinc = AbreTabela.SqlSELECT(SQLEmpVinc)
    Vinculo_Empresa = Not (TblConsEmpVinc.EOF)
    Set TblConsEmpVinc = Nothing
End Function
Public Function Vinculo_EmpresaVinculo(ByVal EmpresaBase As String) As Integer
    Dim SQLEmpVinc As String
    SQLEmpVinc = " SELECT Empresa FROM VinculoEmpresa" + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " WHERE" + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " Codigo = " + MSqlStr(EmpresaBase)
    Set TblConsEmpVinc = AbreTabela.SqlSELECT(SQLEmpVinc)
    Vinculo_EmpresaVinculo = TblConsEmpVinc(0)
    Set TblConsEmpVinc = Nothing
End Function
Public Function Vinculo_Empresas(ByVal Empresa As String, Optional ByVal AND_WHERE As String = "AND", Optional ByVal Campo As String = "Empresa") As String
    Dim SQLEmpVinc As String
    '****************************************************************************************************************************
    SQLEmpVinc = " " + Left(AND_WHERE + Space(6), 6) + Campo + " IN (SELECT Codigo FROM CadEmpresa"
    If Empresa > "50" Then
        SQLEmpVinc = SQLEmpVinc + " WHERE Codigo > " + MSqlStr("50")
    Else
        SQLEmpVinc = SQLEmpVinc + " WHERE Codigo <= " + MSqlStr("50")
    End If
    SQLEmpVinc = SQLEmpVinc + " AND   SUBSTR(Cnpj,1,10) IN (SELECT SUBSTR(Cnpj,1,10) FROM CadEmpresa WHERE Codigo = " + MSqlStr(Empresa) + "))"
    Vinculo_Empresas = SQLEmpVinc
    '****************************************************************************************************************************
End Function
Public Function Vinculo_GrupoEmpresa(ByVal AND_WHERE As String, ByVal CpoTabela As String, ByVal Sistema As String, ByVal Empresa As String) As String
    Dim SQLVinc As String
    Dim SQLRetVinc As String
    Dim SQLRetVincOk As Boolean
    '****************************************************************************************************************************
    SQLVinc = " SELECT  Associacao" + Chr(13)
    SQLVinc = SQLVinc + " FROM CadEmpresaGrupo" + Chr(13)
    SQLVinc = SQLVinc + " WHERE Sistema = " + MSqlStr(UCase(Sistema)) + Chr(13)
    SQLVinc = SQLVinc + " AND   Empresa IN(" + Chr(13)
    SQLVinc = SQLVinc + "                  SELECT  Empresa" + Chr(13)
    SQLVinc = SQLVinc + "                  FROM CadEmpresaGrupo" + Chr(13)
    SQLVinc = SQLVinc + "                  WHERE Sistema = " + MSqlStr(UCase(Sistema)) + Chr(13)
    SQLVinc = SQLVinc + "                  AND   Associacao = " + MSqlStr(Empresa) + Chr(13)
    SQLVinc = SQLVinc + "                  )" + Chr(13)
    SQLVinc = SQLVinc + " ORDER BY Associacao"
    Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsSqlVinc.EOF Then
        SQLRetVinc = ""
    Else
        TblConsSqlVinc.MoveFirst
        SQLRetVinc = " " + Left(AND_WHERE + Space(6), 6) + CpoTabela + " IN ("
        SQLRetVincOk = False
        While Not (TblConsSqlVinc.EOF)
            If SQLRetVincOk = True Then
                SQLRetVinc = SQLRetVinc + ","
            End If
            SQLRetVinc = SQLRetVinc + MSqlStr(TblConsSqlVinc("Associacao"))
            SQLRetVincOk = True
            TblConsSqlVinc.MoveNext
        Wend
        SQLRetVinc = SQLRetVinc + ")"
    End If
    Set TblConsSqlVinc = Nothing
    '****************************************************************************************************************************
    Vinculo_GrupoEmpresa = SQLRetVinc
    '****************************************************************************************************************************
End Function
Public Function Vinculo_EmpresaCabeca(ByVal Empresa As String, ByVal Sistema As String) As String
    Dim SQLEmpVinc As String
    '****************************************************************************************************************************
    SQLEmpVinc = " SELECT Empresa FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase(Sistema)) + " AND   Associacao = " + MSqlStr(Empresa)
    Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLEmpVinc)
    If TblConsSqlVinc.EOF Then
        Vinculo_EmpresaCabeca = Empresa
    Else
        Vinculo_EmpresaCabeca = TblConsSqlVinc("Empresa")
    End If
    Set TblConsSqlVinc = Nothing
    '****************************************************************************************************************************
End Function
Public Function Vinculo_EmpresaTabela(ByVal Empresa As String, ByVal Tabela As String) As String
    Dim SQLEmpVinc As String
    SQLEmpVinc = " SELECT Codigo FROM " + Tabela + Chr(13)
    SQLEmpVinc = SQLEmpVinc + " WHERE CnpjCpf IN (SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(Empresa) + ")"
    Set TblConsEmpVinc = AbreTabela.SqlSELECT(SQLEmpVinc)
    If Not (TblConsEmpVinc.EOF) Then
       Vinculo_EmpresaTabela = TblConsEmpVinc("Codigo")
    Else
       Vinculo_EmpresaTabela = "00000-0"
    End If
    Set TblConsEmpVinc = Nothing
End Function
Public Function Vinculo_ProdutoDecreto(ByVal CodProd As String, ByVal DataBase As Date, Optional ByVal VerData As Boolean = False) As String
    SQLVinc = " SELECT * FROM (" + Chr(13)
    SQLVinc = SQLVinc + "       SELECT Decreto,Data FROM CadProdutoDecreto " + Chr(13)
    SQLVinc = SQLVinc + "        WHERE Codigo = " + MSqlStr(CodProd)
    SQLVinc = SQLVinc + "        AND   Data <= " + MSqlDat(DataBase)
    SQLVinc = SQLVinc + "        ORDER BY Data DESC"
    SQLVinc = SQLVinc + "       )"
    SQLVinc = SQLVinc + " WHERE ROWNUM = 1 "
    Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsSqlVinc.EOF Then
        Vinculo_ProdutoDecreto = "0000"
    Else
        If VerData = False Then
            Vinculo_ProdutoDecreto = TblConsSqlVinc("Decreto")
        Else
            Vinculo_ProdutoDecreto = TblConsSqlVinc("Decreto") + " " + MFormat(TblConsSqlVinc("Data"), "##/##/####")
        End If
    End If
    Set TblConsSqlVinc = Nothing
End Function
Public Function Vinculo_ProdutoDepto(ByVal CodProd As String, ByVal DataBase As Date, Optional VerData As Boolean = False) As String
    SQLVinc = " SELECT * FROM ("
    SQLVinc = SQLVinc + "       SELECT Codigo,Inicio FROM CadProdutoDeptoHis " + Chr(13)
    SQLVinc = SQLVinc + "        WHERE Produto = " + MSqlStr(CodProd) + Chr(13)
    SQLVinc = SQLVinc + "        AND   Inicio <= " + MSqlDat(DataBase) + Chr(13)
    SQLVinc = SQLVinc + "        ORDER BY Inicio DESC" + Chr(13)
    SQLVinc = SQLVinc + "       )" + Chr(13)
    SQLVinc = SQLVinc + " WHERE ROWNUM = 1 " + Chr(13)
    Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsSqlVinc.EOF Then
        Vinculo_ProdutoDepto = "00"
    Else
        If VerData = False Then
            Vinculo_ProdutoDepto = TblConsSqlVinc("Codigo")
        Else
            Vinculo_ProdutoDepto = TblConsSqlVinc("Codigo") + " " + MFormat(TblConsSqlVinc("Data"), "##/##/####")
        End If
    End If
    Set TblConsSqlVinc = Nothing
End Function
Public Function Vinculo_ProdutoMasc(ByVal CodProd As String, ByVal Tamanho As Integer, Optional ByVal SepararMilhar As Boolean = False) As String
    SQLVinc = " SELECT Decimais" + Chr(13)
    SQLVinc = SQLVinc + " FROM  CadProduto P,CadProdutoUnidade U" + Chr(13)
    SQLVinc = SQLVinc + " WHERE P.Unidade = U.Codigo" + Chr(13)
    SQLVinc = SQLVinc + " AND   P.Codigo = " + MSqlStr(CodProd)
    Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsSqlVinc.EOF Then
        Decimais = 0
    Else
        Decimais = TblConsSqlVinc("Decimais")
    End If
    Set TblConsSqlVinc = Nothing
    Mas = ""
    For ALoop = Tamanho To 1 Step -1
        If Len(Mas) = Decimais And Decimais <> 0 Then
           Mas = "," + Mas
        End If
        If ALoop = Tamanho Or Len(Mas) < Decimais Then
           Mas = "#" + Mas
        Else
           Mas = "9" + Mas
        End If
    Next ALoop
    Mas = Replace(Mas, "9,###", "#,###")
    If SepararMilhar = True Then
        SepararMilharOk = False
        SepararMilharNum = 0
        For ALoop = InStr(Mas, "9#") + 1 To 1 Step -1
            SepararMilharNum = SepararMilharNum + 1
            If SepararMilharNum = 4 Then
               Mid(Mas, ALoop, 1) = "."
               SepararMilharNum = 0
            End If
        Next ALoop
    End If
    Mas = Right(Mas, Tamanho)
    If Left(Mas, 1) = "." Then Mid(Mas, 1, 1) = "9"
    Vinculo_ProdutoMasc = Right(Mas, Tamanho)
End Function
Public Function Vinculo_ProdutoSTrib(ByVal CodProd As String, ByVal DataBase As Date, Optional ByVal ForaEstado As Boolean = False, Optional ByVal VerCodigo As Boolean = True, Optional ByVal VerTipo As Boolean = False, Optional ByVal VerData As Boolean = False) As String
    Dim STrib As String
    Dim STribCod As String
    Dim STribTip As String
    Dim STribDat As String
    SQLVinc = " SELECT * FROM (" + Chr(13)
    If ForaEstado = False Then
        SQLVinc = SQLVinc + "       SELECT Codigo,Inicio FROM CadProdutoSTrib" + Chr(13)
    Else
        SQLVinc = SQLVinc + "       SELECT Codigo,Inicio FROM CadProdutoSTribFE" + Chr(13)
    End If
    SQLVinc = SQLVinc + "        WHERE Produto = " + MSqlStr(CodProd)
    SQLVinc = SQLVinc + "        AND   Inicio <= " + MSqlDat(DataBase)
    SQLVinc = SQLVinc + "        ORDER BY Inicio DESC"
    SQLVinc = SQLVinc + "       )"
    SQLVinc = SQLVinc + " WHERE ROWNUM = 1 "
    Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsSqlVinc.EOF Then
        STribCod = "000"
    Else
        STribCod = TblConsSqlVinc("Codigo")
        STribDat = MFormat(TblConsSqlVinc("Inicio"), "##/##/####")
    End If
    Set TblConsSqlVinc = Nothing
    If VerTipo = True Then
        SQLVinc = " SELECT Tipo FROM LivSTributaria" + Chr(13)
        SQLVinc = SQLVinc + "  WHERE Codigo = " + MSqlStr(Left(STribCod, 3))
        Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLVinc)
        STribTip = TblConsSqlVinc("Tipo")
        Set TblConsSqlVinc = Nothing
    End If
    If VerCodigo = True Then STrib = STrib + STribCod + " "
    If VerTipo = True Then STrib = STrib + STribTip + " "
    If VerData = True Then STrib = STrib + STribDat
    Vinculo_ProdutoSTrib = Trim(STrib)
End Function
Public Function Vinculo_ProdutoCodEan(ByVal CodProd As String) As String
    SQLVinc = " SELECT Ean,Ean13 FROM CadProduto " + Chr(13)
    SQLVinc = SQLVinc + " WHERE Codigo = " + MSqlStr(CodProd)
    Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsSqlVinc.EOF Then
        Vinculo_ProdutoCodEan = ""
    Else
        If TblConsSqlVinc("Ean") <> "0000000000000" Then
            Vinculo_ProdutoCodEan = "0000000000000"
        Else
            Vinculo_ProdutoCodEan = TblConsSqlVinc("Ean13")
        End If
    End If
    Set TblConsSqlVinc = Nothing
End Function
Public Function Vinculo_ProdutoEanCod(ByVal EanProd As String) As String
    SQLVinc = " SELECT Codigo FROM CadProduto " + Chr(13)
    SQLVinc = SQLVinc + " WHERE Ean = " + MSqlStr(EanProd) + Chr(13)
    SQLVinc = SQLVinc + " OR    Ean13 = " + MSqlStr(EanProd)
    Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsSqlVinc.EOF Then
        Vinculo_ProdutoEanCod = ""
    Else
        Vinculo_ProdutoEanCod = TblConsSqlVinc("Codigo")
    End If
    Set TblConsSqlVinc = Nothing
End Function
Public Function Vinculo_ProdutoVasilhame(ByVal CodProd As String) As String
    If CodProd = "" Then
       Vinculo_ProdutoVasilhame = ""
       Exit Function
    End If
    SQLVinc = " SELECT Codigo FROM CadProdutoVasilhame " + Chr(13)
    SQLVinc = SQLVinc + " WHERE Produto = " + MSqlStr(CodProd)
    Set TblConsSqlVinc = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsSqlVinc.EOF Then
        Vinculo_ProdutoVasilhame = ""
    Else
        Vinculo_ProdutoVasilhame = TblConsSqlVinc("Codigo")
    End If
    Set TblConsSqlVinc = Nothing
End Function
Public Function Vinculo_Departamento(ByVal CodProd As String, ByVal DataBase As Date, ByVal UF As String, ByVal Cfop As String, Optional ByVal Mensagem As Boolean = False) As String
    Decreto = Vinculo_ProdutoDecreto(CodProd, DataBase)
    '****************************************************************************************************************************
    SQLVinc = " SELECT CfopSt FROM LivCfop " + Chr(13)
    SQLVinc = SQLVinc + " WHERE Codigo = " + MSqlStr(Cfop)
    Set TblConsLivCfop = AbreTabela.SqlSELECT(SQLVinc)
    Chave = Decreto + "-" + UF + "-" + Cfop
    ChaveST = Decreto + "-" + Right(UF, 2) + "-" + TblConsLivCfop("CfopSt")
    Set TblConsLivCfop = Nothing
    '****************************************************************************************************************************
    SQLVinc = " SELECT Chave,IcmsSituacao FROM LivDepartamento " + Chr(13)
    SQLVinc = SQLVinc + " WHERE Chave = " + MSqlStr(Chave)
    Set TblConsDecreto = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsDecreto.EOF Then
        SQLVinc = " SELECT Chave FROM LivDepartamento " + Chr(13)
        SQLVinc = SQLVinc + " WHERE Chave = " + MSqlStr(ChaveST)
        Set TblConsDecreto = AbreTabela.SqlSELECT(SQLVinc)
        If TblConsDecreto.EOF Then
            If Mensagem = True Then
                Ms = "PRODUTO : " + CodProd + " DATA BASE : " + Format(DataBase, "DD/MM/YYYY") + " UF : " + UF + " CFOP : " + Cfop + Chr(13) + Chr(13)
                Ms = Ms + "             Não Cadastrado O DECRETO : " + ChaveST + " ..."
                MsgBox UCase(Ms), vbCritical, "Atenção !!!"
            End If
        End If
    Else
        If TblConsDecreto("IcmsSituacao") = "ST" Then
            SQLVinc = " SELECT Chave FROM LivDepartamento " + Chr(13)
            SQLVinc = SQLVinc + " WHERE Chave = " + MSqlStr(ChaveST)
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQLVinc)
            If TblConsDecreto.EOF Then
                If Mensagem = True Then
                    Ms = "PRODUTO : " + CodProd + " DATA BASE : " + Format(DataBase, "DD/MM/YYYY") + " UF : " + UF + " CFOP : " + Cfop + Chr(13) + Chr(13)
                    Ms = Ms + "             Não Cadastrado O DECRETO : " + ChaveST + " ..."
                    MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                End If
            End If
        End If
    End If
    '****************************************************************************************************************************
    If IsNull(TblConsDecreto("Chave")) Then
        Vinculo_Departamento = Decreto + "-SP-0000"
    Else
        Vinculo_Departamento = MNull(TblConsDecreto("Chave"))
    End If
    '****************************************************************************************************************************
    Set TblConsDecreto = Nothing
End Function
Public Function Vinculo_DepartamentoServ(ByVal CodProd As String, ByVal DataBase As Date, Optional ByVal Mensagem As Boolean = False) As String
    Decreto = Vinculo_ProdutoDecreto(CodProd, DataBase)
    '****************************************************************************************************************************
    SQLVinc = " SELECT SUBSTR(Cep,1,4) AS Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivCep = AbreTabela.SqlSELECT(SQLVinc)
    Cep = TblConsLivCep("Cep")
    Set TblConsLivCfop = Nothing
    '****************************************************************************************************************************
    SQLVinc = " SELECT Setor FROM CadProduto WHERE Codigo = " + MSqlStr(CodProd)
    Set TblConsLivSet = AbreTabela.SqlSELECT(SQLVinc)
    Setor = TblConsLivSet("Setor")
    Set TblConsLivSet = Nothing
    '****************************************************************************************************************************
    Chave = Decreto + "-" + Setor + "-" + Cep
    '****************************************************************************************************************************
    SQLVinc = " SELECT Chave FROM LivDepartamentoServ " + Chr(13)
    SQLVinc = SQLVinc + " WHERE Chave = " + MSqlStr(Chave)
    Set TblConsDecreto = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsDecreto.EOF Then
        If Mensagem = True Then
            Ms = "PRODUTO : " + CodProd + " DATA BASE : " + Format(DataBase, "DD/MM/YYYY") + " SETOR : " + Setor + " CEP : " + Cep + Chr(13) + Chr(13)
            Ms = Ms + "             Não Cadastrado O DECRETO : " + ChaveST + " ..."
            MsgBox UCase(Ms), vbCritical, "Atenção !!!"
        End If
    End If
    '****************************************************************************************************************************
    If IsNull(TblConsDecreto("Chave")) Then
        Vinculo_DepartamentoServ = Decreto + "-00-0000"
    Else
        Vinculo_DepartamentoServ = MNull(TblConsDecreto("Chave"))
    End If
    '****************************************************************************************************************************
    Set TblConsDecreto = Nothing
End Function
Public Function Vinculo_PVV(ByVal CodProd As String, ByVal DataBase As Date) As String
    SQLVinc = " SELECT * FROM ( " + Chr(13)
    SQLVinc = SQLVinc + "                SELECT * FROM CadProdutoPvv" + Chr(13)
    SQLVinc = SQLVinc + "                WHERE Codigo = " + MSqlStr(CodProd) + Chr(13)
    SQLVinc = SQLVinc + "                AND   Data <= " + MSqlDat(DataBase) + Chr(13)
    SQLVinc = SQLVinc + "                ORDER BY Data DESC" + Chr(13)
    SQLVinc = SQLVinc + "                )" + Chr(13)
    SQLVinc = SQLVinc + " WHERE ROWNUM = 1" + Chr(13)
    Set TblConsVincPvv = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsVincPvv.EOF Then
        Vinculo_PVV = ""
    Else
        If TblConsVincPvv("Iva") <> 0 Then
            Vinculo_PVV = "IVA:" + MFormat(TblConsVincPvv("Iva"), "99999999#,###")
        Else
            Vinculo_PVV = "PVV:" + MFormat(TblConsVincPvv("Pvv"), "9999999#,####")
        End If
    End If
    Set TblConsVincPvv = Nothing
End Function
Public Function Vinculo_Pauta(ByVal CodProd As String, ByVal DataBase As Date, ByVal UF As String) As String
    SQLVinc = " SELECT CompraFator,ConversorFator,Volume FROM CadProduto" + Chr(13)
    SQLVinc = SQLVinc + " WHERE Codigo = " + MSqlStr(CodProd) + Chr(13)
    Set TblConsVincPauta = AbreTabela.SqlSELECT(SQLVinc)
    Prop = TblConsVincPauta("ConversorFator") / TblConsVincPauta("CompraFator")
    Litros = MVal(TblConsVincPauta("Volume"))
    Set TblConsVincPauta = Nothing
    '****************************************************************************************************************************
    SQLVinc = " SELECT * FROM ( " + Chr(13)
    SQLVinc = SQLVinc + "                SELECT * FROM CadProdutoPauta" + Chr(13)
    SQLVinc = SQLVinc + "                WHERE Codigo = " + MSqlStr(CodProd) + Chr(13)
    SQLVinc = SQLVinc + "                AND   Data <= " + MSqlDat(DataBase) + Chr(13)
    SQLVinc = SQLVinc + "                AND   UF = " + MSqlStr(UF) + Chr(13)
    SQLVinc = SQLVinc + "                ORDER BY Data DESC" + Chr(13)
    SQLVinc = SQLVinc + "                )" + Chr(13)
    SQLVinc = SQLVinc + " WHERE ROWNUM = 1" + Chr(13)
    Set TblConsVincPauta = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsVincPauta.EOF Then
        Vinculo_Pauta = ""
    Else
        If CDate(DataBase) < "01/01/2009" Then
            Vinculo_Pauta = MFormat(TblConsVincPauta("Icms") * Prop, "99999999#,####") + " ICMS/IPI" + MFormat(TblConsVincPauta("Ipi") * Prop, "99999999#,#####")
        Else
            Vinculo_Pauta = MFormat(TblConsVincPauta("Icms") * Prop, "99999999#,####") + " ICMS/IPI" + MFormat(TblConsVincPauta("Ipi") * Litros, "99999999#,#####")
        End If
    End If
    Set TblConsVincPauta = Nothing
End Function
Public Function Vinculo_PautaPisCofins(ByVal CodProd As String, ByVal DataBase As Date) As String
    SQLVinc = " SELECT CompraFator,ConversorFator,Volume FROM CadProduto" + Chr(13)
    SQLVinc = SQLVinc + " WHERE Codigo = " + MSqlStr(CodProd) + Chr(13)
    Set TblConsVincPauta = AbreTabela.SqlSELECT(SQLVinc)
    Prop = TblConsVincPauta("ConversorFator") / TblConsVincPauta("CompraFator")
    Litros = MVal(Volume)
    Set TblConsVincPauta = Nothing
    '****************************************************************************************************************************
    SQLVinc = " SELECT * FROM ( " + Chr(13)
    SQLVinc = SQLVinc + "                SELECT * FROM LivPisCofinsPauta" + Chr(13)
    SQLVinc = SQLVinc + "                WHERE Codigo = " + MSqlStr(CodProd) + Chr(13)
    SQLVinc = SQLVinc + "                AND   Data <= " + MSqlDat(DataBase) + Chr(13)
    SQLVinc = SQLVinc + "                ORDER BY Data DESC" + Chr(13)
    SQLVinc = SQLVinc + "                )" + Chr(13)
    SQLVinc = SQLVinc + " WHERE ROWNUM = 1" + Chr(13)
    Set TblConsVincPauta = AbreTabela.SqlSELECT(SQLVinc)
    If TblConsVincPauta.EOF Then
        Vinculo_PautaPisCofins = ""
    Else
        Vinculo_PautaPisCofins = MFormat(TblConsVincPauta("ValorPis") * Prop, "99999999#,####") + " PIS/COFINS" + MFormat(TblConsVincPauta("ValorCofins") * Prop * Litros, "99999999#,#####")
    End If
    Set TblConsVincPauta = Nothing
    
  ' Pis = MVal(MLeft(Vinculo_PautaPisCofins("00003-5", "27/07/2009"), "PIS"))
  ' Cofins = MVal(MRight(Vinculo_PautaPisCofins("00003-5", "27/07/2009"), "COFINS"))
    
End Function
Public Function Vinculo_Ativo(ByVal CpoEntrada As String, ByVal CpoSaida As String, Optional ByVal DataInicial As String, Optional ByVal DataFinal As String) As String
    '****************************************************************************************************************************
    Dim SqlTmp As String
    '****************************************************************************************************************************
    SqlTmp = ""
    SqlTmp = SqlTmp + " (" + CpoEntrada + " <= " + MSqlDat(DataFinal)
    SqlTmp = SqlTmp + "  AND"
    SqlTmp = SqlTmp + "  ("
    SqlTmp = SqlTmp + "   " + CpoSaida + " IS NULL"
    SqlTmp = SqlTmp + "   OR"
    SqlTmp = SqlTmp + "   " + CpoSaida + " > " + MSqlDat(DataFinal)
    SqlTmp = SqlTmp + "   OR"
    SqlTmp = SqlTmp + "   ("
    SqlTmp = SqlTmp + "    " + CpoSaida + " >= " + MSqlDat(DataInicial)
    SqlTmp = SqlTmp + "    AND"
    SqlTmp = SqlTmp + "    " + CpoSaida + " <= " + MSqlDat(DataFinal)
    SqlTmp = SqlTmp + "   )"
    SqlTmp = SqlTmp + "  )"
    SqlTmp = SqlTmp + " )"
    Vinculo_Ativo = ReplaceAll(SqlTmp, "  ", " ")
End Function
Public Function Vinculo_Codigo(ByVal Codigo As String, ByVal Tabela As String) As String
    '****************************************************************************************************************************
    Dim SqlTmp As String
    '****************************************************************************************************************************
    SqlTmp = " IN " + Chr(13)
    SqlTmp = SqlTmp + " (" + Chr(13)
    SqlTmp = SqlTmp + "  SELECT Codigo FROM " + Tabela + " " + Chr(13)
    SqlTmp = SqlTmp + "  WHERE Codigo IN(" + Chr(13)
    SqlTmp = SqlTmp + "                  SELECT Codigo FROM " + Tabela + " " + Chr(13)
    SqlTmp = SqlTmp + "                  WHERE Codigo = " + MSqlStr(Codigo) + " OR  Vinculo = " + MSqlStr(Codigo) + Chr(13)
    SqlTmp = SqlTmp + "                  UNION " + Chr(13)
    SqlTmp = SqlTmp + "                  SELECT Vinculo FROM " + Tabela + " " + Chr(13)
    SqlTmp = SqlTmp + "                  WHERE Codigo = " + MSqlStr(Codigo) + " OR  Vinculo = " + MSqlStr(Codigo) + Chr(13)
    SqlTmp = SqlTmp + "                 )" + Chr(13)
    SqlTmp = SqlTmp + " UNION " + Chr(13)
    SqlTmp = SqlTmp + " SELECT Codigo FROM " + Tabela + " " + Chr(13)
    SqlTmp = SqlTmp + " WHERE Vinculo IN(" + Chr(13)
    SqlTmp = SqlTmp + "                  SELECT Codigo FROM " + Tabela + " " + Chr(13)
    SqlTmp = SqlTmp + "                  WHERE Codigo = " + MSqlStr(Codigo) + " OR  Vinculo = " + MSqlStr(Codigo) + Chr(13)
    SqlTmp = SqlTmp + "                  UNION " + Chr(13)
    SqlTmp = SqlTmp + "                  SELECT Vinculo FROM " + Tabela + " " + Chr(13)
    SqlTmp = SqlTmp + "                  WHERE Codigo = " + MSqlStr(Codigo) + " OR  Vinculo = " + MSqlStr(Codigo) + Chr(13)
    SqlTmp = SqlTmp + "                 )" + Chr(13)
    SqlTmp = SqlTmp + " )"
    '****************************************************************************************************************************
    Vinculo_Codigo = SqlTmp
End Function
Public Function Vinculo_CCusto(ByVal Cod_Ref As String)
    Dim SQLCCVinc As String
    SQLCCVinc = " SELECT Codigo FROM CadCCusto" + Chr(13)
    SQLCCVinc = SQLCCVinc + " WHERE" + Chr(13)
    SQLCCVinc = SQLCCVinc + " Referencia = " + MSqlStr(Cod_Ref)
    Set TblConsCCVinc = AbreTabela.SqlSELECT(SQLCCVinc)
    If TblConsCCVinc.EOF Then
        Set TblConsCCVinc = Nothing
        If Len(Cod_Ref) <= 5 Then
            Vinculo_CCusto = MFormat(Left(Cod_Ref, 5), "#####")
        Else
            Vinculo_CCusto = Cod_Ref
        End If
    Else
        Vinculo_CCusto = TblConsCCVinc("Codigo")
    End If
    Set TblConsCCVinc = Nothing
End Function
Public Function Vinculo_TM(ByVal TV_Campo As String) As String
    Dim SqlTMVinc As String
    Dim MVincRx As String
    SqlTMVinc = " SELECT Tp.Codigo AS  Codigo FROM CadTipoMovimento Tp,CadTipoMovimento Tv" + Chr(13)
    SqlTMVinc = SqlTMVinc + " WHERE Tp.Vinculo = Tv.Codigo" + Chr(13) + Chr(13)
    SqlTMVinc = SqlTMVinc + " AND " + Replace(UCase(TV_Campo), UCase("Tv_"), "Tv.")
    Set TblConsTMVinc = AbreTabela.SqlSELECT(SqlTMVinc)
    MVincRx = ""
    If Not (TblConsTMVinc.EOF) Then
        MVincRx = "("
        TblConsTMVinc.MoveFirst
        While Not (TblConsTMVinc.EOF)
            MVincRx = MVincRx + MSqlStr(TblConsTMVinc("Codigo")) + ","
            TblConsTMVinc.MoveNext
        Wend
    End If
    Set TblConsTMVinc = Nothing
    Vinculo_TM = Left(MVincRx, Len(MVincRx) - 1) + ")"
End Function
Public Function Vinculo_UF(ByVal UF As String) As Boolean
    If UF = "AC" Then Vinculo_UF = True: Exit Function
    If UF = "AL" Then Vinculo_UF = True: Exit Function
    If UF = "AM" Then Vinculo_UF = True: Exit Function
    If UF = "AP" Then Vinculo_UF = True: Exit Function
    If UF = "BA" Then Vinculo_UF = True: Exit Function
    If UF = "CE" Then Vinculo_UF = True: Exit Function
    If UF = "DF" Then Vinculo_UF = True: Exit Function
    If UF = "ES" Then Vinculo_UF = True: Exit Function
    If UF = "FN" Then Vinculo_UF = True: Exit Function
    If UF = "GO" Then Vinculo_UF = True: Exit Function
    If UF = "MA" Then Vinculo_UF = True: Exit Function
    If UF = "MG" Then Vinculo_UF = True: Exit Function
    If UF = "MS" Then Vinculo_UF = True: Exit Function
    If UF = "MT" Then Vinculo_UF = True: Exit Function
    If UF = "PA" Then Vinculo_UF = True: Exit Function
    If UF = "PB" Then Vinculo_UF = True: Exit Function
    If UF = "PE" Then Vinculo_UF = True: Exit Function
    If UF = "PI" Then Vinculo_UF = True: Exit Function
    If UF = "PR" Then Vinculo_UF = True: Exit Function
    If UF = "RJ" Then Vinculo_UF = True: Exit Function
    If UF = "RN" Then Vinculo_UF = True: Exit Function
    If UF = "RO" Then Vinculo_UF = True: Exit Function
    If UF = "RR" Then Vinculo_UF = True: Exit Function
    If UF = "RS" Then Vinculo_UF = True: Exit Function
    If UF = "SC" Then Vinculo_UF = True: Exit Function
    If UF = "SE" Then Vinculo_UF = True: Exit Function
    If UF = "SP" Then Vinculo_UF = True: Exit Function
    If UF = "TO" Then Vinculo_UF = True: Exit Function
End Function
Public Function Vinculo_Cod_UF(ByVal UF As String) As String
    If UF = "AC" Then Vinculo_Cod_UF = "01": Exit Function
    If UF = "AL" Then Vinculo_Cod_UF = "02": Exit Function
    If UF = "AM" Then Vinculo_Cod_UF = "04": Exit Function
    If UF = "AP" Then Vinculo_Cod_UF = "03": Exit Function
    If UF = "BA" Then Vinculo_Cod_UF = "05": Exit Function
    If UF = "CE" Then Vinculo_Cod_UF = "06": Exit Function
    If UF = "DF" Then Vinculo_Cod_UF = "07": Exit Function
    If UF = "ES" Then Vinculo_Cod_UF = "08": Exit Function
    If UF = "FN" Then Vinculo_Cod_UF = "20": Exit Function
    If UF = "GO" Then Vinculo_Cod_UF = "10": Exit Function
    If UF = "MA" Then Vinculo_Cod_UF = "12": Exit Function
    If UF = "MG" Then Vinculo_Cod_UF = "14": Exit Function
    If UF = "MS" Then Vinculo_Cod_UF = "28": Exit Function
    If UF = "MT" Then Vinculo_Cod_UF = "13": Exit Function
    If UF = "PA" Then Vinculo_Cod_UF = "15": Exit Function
    If UF = "PB" Then Vinculo_Cod_UF = "16": Exit Function
    If UF = "PE" Then Vinculo_Cod_UF = "18": Exit Function
    If UF = "PI" Then Vinculo_Cod_UF = "19": Exit Function
    If UF = "PR" Then Vinculo_Cod_UF = "17": Exit Function
    If UF = "RJ" Then Vinculo_Cod_UF = "22": Exit Function
    If UF = "RN" Then Vinculo_Cod_UF = "20": Exit Function
    If UF = "RO" Then Vinculo_Cod_UF = "23": Exit Function
    If UF = "RR" Then Vinculo_Cod_UF = "24": Exit Function
    If UF = "RS" Then Vinculo_Cod_UF = "21": Exit Function
    If UF = "SC" Then Vinculo_Cod_UF = "25": Exit Function
    If UF = "SE" Then Vinculo_Cod_UF = "27": Exit Function
    If UF = "SP" Then Vinculo_Cod_UF = "26": Exit Function
    If UF = "TO" Then Vinculo_Cod_UF = "29": Exit Function
End Function
Public Function Vinculo_Cod_Pais(ByVal Pais As String) As String
    If Pais = "AFEGANISTÃO" Then Vinculo_Cod_Pais = "0132": Exit Function
    If Pais = "ÁFRICA DO SUL" Then Vinculo_Cod_Pais = "7560": Exit Function
    If Pais = "ALBÂNIA" Then Vinculo_Cod_Pais = "0175": Exit Function
    If Pais = "ALEMANHA" Then Vinculo_Cod_Pais = "0230": Exit Function
    If Pais = "ANDORRA SIM" Then Vinculo_Cod_Pais = "0370": Exit Function
    If Pais = "ANGOLA" Then Vinculo_Cod_Pais = "0400": Exit Function
    If Pais = "ANGUILLA" Then Vinculo_Cod_Pais = "0418": Exit Function
    If Pais = "ANTIGUA E BARBUDA" Then Vinculo_Cod_Pais = "0434": Exit Function
    If Pais = "ANTILHAS HOLANDESAS" Then Vinculo_Cod_Pais = "0477": Exit Function
    If Pais = "ARÁBIA SAUDITA" Then Vinculo_Cod_Pais = "0531": Exit Function
    If Pais = "ARGÉLIA" Then Vinculo_Cod_Pais = "0590": Exit Function
    If Pais = "ARGENTINA" Then Vinculo_Cod_Pais = "0639": Exit Function
    If Pais = "ARMÊNIA" Then Vinculo_Cod_Pais = "0647": Exit Function
    If Pais = "ARUBA" Then Vinculo_Cod_Pais = "0655": Exit Function
    If Pais = "AUSTRÁLIA" Then Vinculo_Cod_Pais = "0698": Exit Function
    If Pais = "ÁUSTRIA" Then Vinculo_Cod_Pais = "0728": Exit Function
    If Pais = "AZERBAIJÃO, REPÚBLICA DO" Then Vinculo_Cod_Pais = "0736": Exit Function
    If Pais = "BAHAMAS" Then Vinculo_Cod_Pais = "0779": Exit Function
    If Pais = "BAHREIN" Then Vinculo_Cod_Pais = "0809": Exit Function
    If Pais = "BANGLADESH" Then Vinculo_Cod_Pais = "0817": Exit Function
    If Pais = "BARBADOS" Then Vinculo_Cod_Pais = "0833": Exit Function
    If Pais = "BELARUS" Then Vinculo_Cod_Pais = "0850": Exit Function
    If Pais = "BÉLGICA" Then Vinculo_Cod_Pais = "0876": Exit Function
    If Pais = "BELIZE" Then Vinculo_Cod_Pais = "0884": Exit Function
    If Pais = "BENIN" Then Vinculo_Cod_Pais = "2291": Exit Function
    If Pais = "BERMUDAS" Then Vinculo_Cod_Pais = "0906": Exit Function
    If Pais = "BOLÍVIA" Then Vinculo_Cod_Pais = "0973": Exit Function
    If Pais = "BÓSNIA" Then Vinculo_Cod_Pais = "0981": Exit Function
    If Pais = "BOTSUANA" Then Vinculo_Cod_Pais = "1015": Exit Function
    If Pais = "BRASIL" Then Vinculo_Cod_Pais = "1058": Exit Function
    If Pais = "BRUNEI" Then Vinculo_Cod_Pais = "1082": Exit Function
    If Pais = "BULGÁRIA, REPÚBLICA DA" Then Vinculo_Cod_Pais = "1112": Exit Function
    If Pais = "BURKINA FASO" Then Vinculo_Cod_Pais = "0310": Exit Function
    If Pais = "BURUNDI" Then Vinculo_Cod_Pais = "1155": Exit Function
    If Pais = "BUTÃO" Then Vinculo_Cod_Pais = "1198": Exit Function
    If Pais = "CABO VERDE" Then Vinculo_Cod_Pais = "1279": Exit Function
    If Pais = "CAMARÕES" Then Vinculo_Cod_Pais = "1457": Exit Function
    If Pais = "CAMBOJA" Then Vinculo_Cod_Pais = "1414": Exit Function
    If Pais = "CANADÁ" Then Vinculo_Cod_Pais = "1490": Exit Function
    If Pais = "JERSEY E GUERNSEY" Then Vinculo_Cod_Pais = "1504": Exit Function
    If Pais = "CANÁRIAS" Then Vinculo_Cod_Pais = "1511": Exit Function
    If Pais = "CATAR" Then Vinculo_Cod_Pais = "1546": Exit Function
    If Pais = "CAYMAN" Then Vinculo_Cod_Pais = "1376": Exit Function
    If Pais = "CAZAQUISTÃO" Then Vinculo_Cod_Pais = "1538": Exit Function
    If Pais = "CHADE" Then Vinculo_Cod_Pais = "7889": Exit Function
    If Pais = "CHILE" Then Vinculo_Cod_Pais = "1589": Exit Function
    If Pais = "CHINA" Then Vinculo_Cod_Pais = "1600": Exit Function
    If Pais = "CHIPRE" Then Vinculo_Cod_Pais = "1635": Exit Function
    If Pais = "CHRISTMAS" Then Vinculo_Cod_Pais = "5118": Exit Function
    If Pais = "CINGAPURA" Then Vinculo_Cod_Pais = "7412": Exit Function
    If Pais = "COCOS" Then Vinculo_Cod_Pais = "1651": Exit Function
    If Pais = "COLÔMBIA" Then Vinculo_Cod_Pais = "1694": Exit Function
    If Pais = "COMORES" Then Vinculo_Cod_Pais = "1732": Exit Function
    If Pais = "REPÚBLICA DEMOCRÁTICA DO CONGO" Then Vinculo_Cod_Pais = "8885": Exit Function
    If Pais = "CONGO" Then Vinculo_Cod_Pais = "1775": Exit Function
    If Pais = "COOK" Then Vinculo_Cod_Pais = "1830": Exit Function
    If Pais = "CORÉIA" Then Vinculo_Cod_Pais = "1872": Exit Function
    If Pais = "REPÚBLICA DA CORÉIA" Then Vinculo_Cod_Pais = "1902": Exit Function
    If Pais = "COSTA DO MARFIM" Then Vinculo_Cod_Pais = "1937": Exit Function
    If Pais = "COSTA RICA" Then Vinculo_Cod_Pais = "1961": Exit Function
    If Pais = "COVEITE" Then Vinculo_Cod_Pais = "1988": Exit Function
    If Pais = "CROÁCIA" Then Vinculo_Cod_Pais = "1953": Exit Function
    If Pais = "CUBA" Then Vinculo_Cod_Pais = "1996": Exit Function
    If Pais = "DINAMARCA" Then Vinculo_Cod_Pais = "2321": Exit Function
    If Pais = "DJIBUTI" Then Vinculo_Cod_Pais = "7838": Exit Function
    If Pais = "DOMINICA" Then Vinculo_Cod_Pais = "2356": Exit Function
    If Pais = "EGITO" Then Vinculo_Cod_Pais = "2402": Exit Function
    If Pais = "EL SALVADOR" Then Vinculo_Cod_Pais = "6874": Exit Function
    If Pais = "EMIRADOS ÁRABES UNIDOS" Then Vinculo_Cod_Pais = "2445": Exit Function
    If Pais = "EQUADOR" Then Vinculo_Cod_Pais = "2399": Exit Function
    If Pais = "ERITRÉIA" Then Vinculo_Cod_Pais = "2437": Exit Function
    If Pais = "ESCÓCIA" Then Vinculo_Cod_Pais = "6289": Exit Function
    If Pais = "ESLOVACA, REPÚBLICA" Then Vinculo_Cod_Pais = "2470": Exit Function
    If Pais = "ESLOVÊNIA, REPÚBLICA DA" Then Vinculo_Cod_Pais = "2461": Exit Function
    If Pais = "ESPANHA" Then Vinculo_Cod_Pais = "2453": Exit Function
    If Pais = "ESTADOS UNIDOS" Then Vinculo_Cod_Pais = "2496": Exit Function
    If Pais = "ESTÔNIA, REPÚBLICA DA" Then Vinculo_Cod_Pais = "2518": Exit Function
    If Pais = "ETIÓPIA" Then Vinculo_Cod_Pais = "2534": Exit Function
    If Pais = "FALKLAND (ILHAS MALVINAS)" Then Vinculo_Cod_Pais = "2550": Exit Function
    If Pais = "FEROE, ILHAS" Then Vinculo_Cod_Pais = "2593": Exit Function
    If Pais = "FIJI" Then Vinculo_Cod_Pais = "8702": Exit Function
    If Pais = "FILIPINAS" Then Vinculo_Cod_Pais = "2674": Exit Function
    If Pais = "FINLÂNDIA" Then Vinculo_Cod_Pais = "2712": Exit Function
    If Pais = "FORMOSA (TAIWAN)" Then Vinculo_Cod_Pais = "1619": Exit Function
    If Pais = "FRANÇA" Then Vinculo_Cod_Pais = "2755": Exit Function
    If Pais = "GABÃO" Then Vinculo_Cod_Pais = "2810": Exit Function
    If Pais = "GALES, PAÍS DE" Then Vinculo_Cod_Pais = "6289": Exit Function
    If Pais = "GÂMBIA" Then Vinculo_Cod_Pais = "2852": Exit Function
    If Pais = "GANA" Then Vinculo_Cod_Pais = "2895": Exit Function
    If Pais = "GEÓRGIA, REPÚBLICA DA" Then Vinculo_Cod_Pais = "2917": Exit Function
    If Pais = "GIBRALTAR SIM" Then Vinculo_Cod_Pais = "2933": Exit Function
    If Pais = "GRÃ-BRETANHA" Then Vinculo_Cod_Pais = "6289": Exit Function
    If Pais = "GRANADA SIM" Then Vinculo_Cod_Pais = "2976": Exit Function
    If Pais = "GRÉCIA" Then Vinculo_Cod_Pais = "3018": Exit Function
    If Pais = "GROENLÂNDIA" Then Vinculo_Cod_Pais = "3050": Exit Function
    If Pais = "GUADALUPE" Then Vinculo_Cod_Pais = "3093": Exit Function
    If Pais = "GUAM" Then Vinculo_Cod_Pais = "3131": Exit Function
    If Pais = "GUATEMALA" Then Vinculo_Cod_Pais = "3174": Exit Function
    If Pais = "GUIANA" Then Vinculo_Cod_Pais = "3379": Exit Function
    If Pais = "GUIANA FRANCESA" Then Vinculo_Cod_Pais = "3255": Exit Function
    If Pais = "GUINÉ" Then Vinculo_Cod_Pais = "3298": Exit Function
    If Pais = "GUINÉ-BISSAU" Then Vinculo_Cod_Pais = "3344": Exit Function
    If Pais = "GUINÉ-EQUATORIAL" Then Vinculo_Cod_Pais = "3310": Exit Function
    If Pais = "HAITI" Then Vinculo_Cod_Pais = "3417": Exit Function
    If Pais = "HOLANDA (PAÍSES BAIXOS)" Then Vinculo_Cod_Pais = "5738": Exit Function
    If Pais = "HONDURAS" Then Vinculo_Cod_Pais = "3450": Exit Function
    If Pais = "HONG KONG, REGIÃO ADM. ESPECIAL" Then Vinculo_Cod_Pais = "3514": Exit Function
    If Pais = "HUNGRIA, REPÚBLICA DA" Then Vinculo_Cod_Pais = "3557": Exit Function
    If Pais = "IÊMEN" Then Vinculo_Cod_Pais = "3573": Exit Function
    If Pais = "ÍNDIA" Then Vinculo_Cod_Pais = "3611": Exit Function
    If Pais = "INDONÉSIA" Then Vinculo_Cod_Pais = "3654": Exit Function
    If Pais = "INGLATERRA" Then Vinculo_Cod_Pais = "6289": Exit Function
    If Pais = "IRÃ, REPÚBLICA ISLÂMICA DO" Then Vinculo_Cod_Pais = "3727": Exit Function
    If Pais = "IRAQUE" Then Vinculo_Cod_Pais = "3697": Exit Function
    If Pais = "IRLANDA" Then Vinculo_Cod_Pais = "3751": Exit Function
    If Pais = "IRLANDA DO NORTE" Then Vinculo_Cod_Pais = "6289": Exit Function
    If Pais = "ISLÂNDIA" Then Vinculo_Cod_Pais = "3794": Exit Function
    If Pais = "ISRAEL" Then Vinculo_Cod_Pais = "3832": Exit Function
    If Pais = "ITÁLIA" Then Vinculo_Cod_Pais = "3867": Exit Function
    If Pais = "IUGOSLÁVIA, REPÚBLICA FED. DA" Then Vinculo_Cod_Pais = "3883": Exit Function
    If Pais = "JAMAICA" Then Vinculo_Cod_Pais = "3913": Exit Function
    If Pais = "JAPÃO" Then Vinculo_Cod_Pais = "3999": Exit Function
    If Pais = "JOHNSTON, ILHAS" Then Vinculo_Cod_Pais = "3964": Exit Function
    If Pais = "JORDÂNIA" Then Vinculo_Cod_Pais = "4030": Exit Function
    If Pais = "KIRIBATI" Then Vinculo_Cod_Pais = "4111": Exit Function
    If Pais = "LAOS, REP. POP. DEMOCRÁTICA DO" Then Vinculo_Cod_Pais = "4200": Exit Function
    If Pais = "LEBUAN SIM" Then Vinculo_Cod_Pais = "4235": Exit Function
    If Pais = "LESOTO" Then Vinculo_Cod_Pais = "4260": Exit Function
    If Pais = "LETÔNIA, REPÚBLICA DA" Then Vinculo_Cod_Pais = "4278": Exit Function
    If Pais = "LÍBANO" Then Vinculo_Cod_Pais = "4316": Exit Function
    If Pais = "LIBÉRIA SIM" Then Vinculo_Cod_Pais = "4340": Exit Function
    If Pais = "LÍBIA" Then Vinculo_Cod_Pais = "4383": Exit Function
    If Pais = "LIECHTENSTEIN SIM" Then Vinculo_Cod_Pais = "4405": Exit Function
    If Pais = "LITUÂNIA, REPÚBLICA DA" Then Vinculo_Cod_Pais = "4421": Exit Function
    If Pais = "LUXEMBURGO" Then Vinculo_Cod_Pais = "4456": Exit Function
    If Pais = "MACAU" Then Vinculo_Cod_Pais = "4472": Exit Function
    If Pais = "MACEDÔNIA" Then Vinculo_Cod_Pais = "4499": Exit Function
    If Pais = "MADAGASCAR" Then Vinculo_Cod_Pais = "4502": Exit Function
    If Pais = "MADEIRA, ILHA DA SIM" Then Vinculo_Cod_Pais = "4525": Exit Function
    If Pais = "MALÁSIA" Then Vinculo_Cod_Pais = "4553": Exit Function
    If Pais = "MALAVI" Then Vinculo_Cod_Pais = "4588": Exit Function
    If Pais = "MALDIVAS" Then Vinculo_Cod_Pais = "4618": Exit Function
    If Pais = "MÁLI" Then Vinculo_Cod_Pais = "4642": Exit Function
    If Pais = "MALTA SIM" Then Vinculo_Cod_Pais = "4677": Exit Function
    If Pais = "MAN" Then Vinculo_Cod_Pais = "3595": Exit Function
    If Pais = "MARIANAS DO NORTE" Then Vinculo_Cod_Pais = "4723": Exit Function
    If Pais = "MARROCOS" Then Vinculo_Cod_Pais = "4740": Exit Function
    If Pais = "MARSHALL" Then Vinculo_Cod_Pais = "4766": Exit Function
    If Pais = "MARTINICA" Then Vinculo_Cod_Pais = "4774": Exit Function
    If Pais = "MAURÍCIO SIM" Then Vinculo_Cod_Pais = "4855": Exit Function
    If Pais = "MAURITÂNIA" Then Vinculo_Cod_Pais = "4880": Exit Function
    If Pais = "MÉXICO" Then Vinculo_Cod_Pais = "4936": Exit Function
    If Pais = "MIANMAR (BIRMÂNIA)" Then Vinculo_Cod_Pais = "0930": Exit Function
    If Pais = "MICRONÉSIA" Then Vinculo_Cod_Pais = "4995": Exit Function
    If Pais = "MIDWAY, ILHAS" Then Vinculo_Cod_Pais = "4901": Exit Function
    If Pais = "MOÇAMBIQUE" Then Vinculo_Cod_Pais = "5053": Exit Function
    If Pais = "MOLDÁVIA, REPÚBLICA DA" Then Vinculo_Cod_Pais = "4944": Exit Function
    If Pais = "MÔNACO SIM" Then Vinculo_Cod_Pais = "4952": Exit Function
    If Pais = "MONGÓLIA" Then Vinculo_Cod_Pais = "4979": Exit Function
    If Pais = "MONTSERRAT" Then Vinculo_Cod_Pais = "5010": Exit Function
    If Pais = "NAMÍBIA" Then Vinculo_Cod_Pais = "5070": Exit Function
    If Pais = "NAURU SIM" Then Vinculo_Cod_Pais = "5088": Exit Function
    If Pais = "NEPAL" Then Vinculo_Cod_Pais = "5177": Exit Function
    If Pais = "NICARÁGUA" Then Vinculo_Cod_Pais = "5215": Exit Function
    If Pais = "NIGER" Then Vinculo_Cod_Pais = "5258": Exit Function
    If Pais = "NIGÉRIA" Then Vinculo_Cod_Pais = "5282": Exit Function
    If Pais = "NIUE, ILHA SIM" Then Vinculo_Cod_Pais = "5312": Exit Function
    If Pais = "NORFOLK, ILHA" Then Vinculo_Cod_Pais = "5355": Exit Function
    If Pais = "NORUEGA" Then Vinculo_Cod_Pais = "5380": Exit Function
    If Pais = "NOVA CALEDÔNIA" Then Vinculo_Cod_Pais = "5428": Exit Function
    If Pais = "NOVA ZELÂNDIA" Then Vinculo_Cod_Pais = "5487": Exit Function
    If Pais = "OMÃ" Then Vinculo_Cod_Pais = "5568": Exit Function
    If Pais = "PAÍSES BAIXOS (HOLANDA)" Then Vinculo_Cod_Pais = "5738": Exit Function
    If Pais = "PALAU" Then Vinculo_Cod_Pais = "5754": Exit Function
    If Pais = "PANAMÁ SIM" Then Vinculo_Cod_Pais = "5800": Exit Function
    If Pais = "PAPUA NOVA GUINÉ" Then Vinculo_Cod_Pais = "5452": Exit Function
    If Pais = "PAQUISTÃO" Then Vinculo_Cod_Pais = "5762": Exit Function
    If Pais = "PARAGUAI" Then Vinculo_Cod_Pais = "5860": Exit Function
    If Pais = "PERU" Then Vinculo_Cod_Pais = "5894": Exit Function
    If Pais = "PITCAIRN, ILHA" Then Vinculo_Cod_Pais = "5932": Exit Function
    If Pais = "POLINÉSIA FRANCESA" Then Vinculo_Cod_Pais = "5991": Exit Function
    If Pais = "POLÔNIA, REPÚBLICA DA" Then Vinculo_Cod_Pais = "6033": Exit Function
    If Pais = "PORTO RICO" Then Vinculo_Cod_Pais = "6114": Exit Function
    If Pais = "PORTUGAL" Then Vinculo_Cod_Pais = "6076": Exit Function
    If Pais = "QUÊNIA" Then Vinculo_Cod_Pais = "6238": Exit Function
    If Pais = "QUIRGUIZ, REPÚBLICA" Then Vinculo_Cod_Pais = "6254": Exit Function
    If Pais = "REINO UNIDO" Then Vinculo_Cod_Pais = "6289": Exit Function
    If Pais = "REPÚBLICA CENTRO-AFRICANA" Then Vinculo_Cod_Pais = "6408": Exit Function
    If Pais = "REPÚBLICA DOMINICANA" Then Vinculo_Cod_Pais = "6475": Exit Function
    If Pais = "REUNIÃO, ILHA" Then Vinculo_Cod_Pais = "6602": Exit Function
    If Pais = "ROMÊNIA" Then Vinculo_Cod_Pais = "6700": Exit Function
    If Pais = "RUANDA" Then Vinculo_Cod_Pais = "6750": Exit Function
    If Pais = "RÚSSIA" Then Vinculo_Cod_Pais = "6769": Exit Function
    If Pais = "SAARA OCIDENTAL" Then Vinculo_Cod_Pais = "6858": Exit Function
    If Pais = "SALOMÃO, ILHAS" Then Vinculo_Cod_Pais = "6777": Exit Function
    If Pais = "SAMOA SIM" Then Vinculo_Cod_Pais = "6904": Exit Function
    If Pais = "SAMOA AMERICANA" Then Vinculo_Cod_Pais = "6912": Exit Function
    If Pais = "SAN MARINO SIM" Then Vinculo_Cod_Pais = "6971": Exit Function
    If Pais = "SANTA HELENA" Then Vinculo_Cod_Pais = "7102": Exit Function
    If Pais = "SANTA LÚCIA SIM" Then Vinculo_Cod_Pais = "7153": Exit Function
    If Pais = "SÃO CRISTÓVÃO E NEVES SIM" Then Vinculo_Cod_Pais = "6955": Exit Function
    If Pais = "SÃO PEDRO E MIQUELON" Then Vinculo_Cod_Pais = "7005": Exit Function
    If Pais = "SÃO TOMÉ E PRÍNCIPE, ILHAS" Then Vinculo_Cod_Pais = "7200": Exit Function
    If Pais = "SÃO VICENTE E GRANADINAS SIM" Then Vinculo_Cod_Pais = "7056": Exit Function
    If Pais = "SENEGAL" Then Vinculo_Cod_Pais = "7285": Exit Function
    If Pais = "SERRA LEOA" Then Vinculo_Cod_Pais = "7358": Exit Function
    If Pais = "SEYCHELLES SIM" Then Vinculo_Cod_Pais = "7315": Exit Function
    If Pais = "SÍRIA, REPÚBLICA ÁRABE DA" Then Vinculo_Cod_Pais = "7447": Exit Function
    If Pais = "SOMÁLIA" Then Vinculo_Cod_Pais = "7480": Exit Function
    If Pais = "SRI LANKA" Then Vinculo_Cod_Pais = "7501": Exit Function
    If Pais = "SUAZILÂNDIA" Then Vinculo_Cod_Pais = "7544": Exit Function
    If Pais = "SUDÃO" Then Vinculo_Cod_Pais = "7595": Exit Function
    If Pais = "SUÉCIA" Then Vinculo_Cod_Pais = "7641": Exit Function
    If Pais = "SUÍÇA" Then Vinculo_Cod_Pais = "7676": Exit Function
    If Pais = "SURINAME" Then Vinculo_Cod_Pais = "7706": Exit Function
    If Pais = "TADJIQUISTÃO" Then Vinculo_Cod_Pais = "7722": Exit Function
    If Pais = "TAILÂNDIA" Then Vinculo_Cod_Pais = "7765": Exit Function
    If Pais = "TANZÂNIA, REPÚBLICA UNIDA DA" Then Vinculo_Cod_Pais = "7803": Exit Function
    If Pais = "TCHECA, REPÚBLICA" Then Vinculo_Cod_Pais = "7919": Exit Function
    If Pais = "TERRITÓRIO BRITÂNICO OC. ÍNDICO" Then Vinculo_Cod_Pais = "7820": Exit Function
    If Pais = "TIMOR LESTE" Then Vinculo_Cod_Pais = "7951": Exit Function
    If Pais = "TOGO" Then Vinculo_Cod_Pais = "8001": Exit Function
    If Pais = "TONGA SIM" Then Vinculo_Cod_Pais = "8109": Exit Function
    If Pais = "TOQUELAU, ILHAS" Then Vinculo_Cod_Pais = "8052": Exit Function
    If Pais = "TRINIDAD E TOBAGO" Then Vinculo_Cod_Pais = "8150": Exit Function
    If Pais = "TUNÍSIA" Then Vinculo_Cod_Pais = "8206": Exit Function
    If Pais = "TURCAS E CAICOS" Then Vinculo_Cod_Pais = "8230": Exit Function
    If Pais = "TURCOMENISTÃO, REPÚBLICA DO" Then Vinculo_Cod_Pais = "8249": Exit Function
    If Pais = "TURQUIA" Then Vinculo_Cod_Pais = "8273": Exit Function
    If Pais = "TUVALU" Then Vinculo_Cod_Pais = "8281": Exit Function
    If Pais = "UCRÂNIA" Then Vinculo_Cod_Pais = "8311": Exit Function
    If Pais = "UGANDA" Then Vinculo_Cod_Pais = "8338": Exit Function
    If Pais = "URUGUAI" Then Vinculo_Cod_Pais = "8451": Exit Function
    If Pais = "UZBEQUISTÃO, REPÚBLICA DO" Then Vinculo_Cod_Pais = "8478": Exit Function
    If Pais = "VANUATU SIM" Then Vinculo_Cod_Pais = "5517": Exit Function
    If Pais = "VATICANO, ESTADO DA CIDADE DO" Then Vinculo_Cod_Pais = "8486": Exit Function
    If Pais = "VENEZUELA" Then Vinculo_Cod_Pais = "8508": Exit Function
    If Pais = "VIETNÃ" Then Vinculo_Cod_Pais = "8583": Exit Function
    If Pais = "VIRGENS, ILHAS (BRITÂNICAS) SIM" Then Vinculo_Cod_Pais = "8630": Exit Function
    If Pais = "VIRGENS, ILHAS (E.U.A.) SIM" Then Vinculo_Cod_Pais = "8664": Exit Function
    If Pais = "WAKE, ILHA" Then Vinculo_Cod_Pais = "8737": Exit Function
    If Pais = "WALLIS E FUTUNA, ILHAS" Then Vinculo_Cod_Pais = "8753": Exit Function
    If Pais = "ZÂMBIA" Then Vinculo_Cod_Pais = "8907": Exit Function
    If Pais = "ZIMBÁBUE" Then Vinculo_Cod_Pais = "6653": Exit Function
    If Pais = "ZONA DO CANAL DO PANAMÁ" Then Vinculo_Cod_Pais = "8958": Exit Function
End Function
Public Function Vinculo_Pais(ByVal CodPais As String) As String
    If CodPais = "0132" Then Vinculo_Pais = "AFEGANISTÃO": Exit Function
    If CodPais = "7560" Then Vinculo_Pais = "ÁFRICA DO SUL": Exit Function
    If CodPais = "0175" Then Vinculo_Pais = "ALBÂNIA, REPÚBLICA DA": Exit Function
    If CodPais = "0230" Then Vinculo_Pais = "ALEMANHA": Exit Function
    If CodPais = "0370" Then Vinculo_Pais = "ANDORRA": Exit Function
    If CodPais = "0400" Then Vinculo_Pais = "ANGOLA": Exit Function
    If CodPais = "0418" Then Vinculo_Pais = "ANGUILLA": Exit Function
    If CodPais = "0434" Then Vinculo_Pais = "ANTIGUA E BARBUDA": Exit Function
    If CodPais = "0477" Then Vinculo_Pais = "ANTILHAS HOLANDESAS": Exit Function
    If CodPais = "0531" Then Vinculo_Pais = "ARÁBIA SAUDITA": Exit Function
    If CodPais = "0590" Then Vinculo_Pais = "ARGÉLIA": Exit Function
    If CodPais = "0639" Then Vinculo_Pais = "ARGENTINA": Exit Function
    If CodPais = "0647" Then Vinculo_Pais = "ARMÊNIA, REPÚBLICA DA": Exit Function
    If CodPais = "0655" Then Vinculo_Pais = "ARUBA": Exit Function
    If CodPais = "0698" Then Vinculo_Pais = "AUSTRÁLIA": Exit Function
    If CodPais = "0728" Then Vinculo_Pais = "ÁUSTRIA": Exit Function
    If CodPais = "0736" Then Vinculo_Pais = "AZERBAIJÃO, REPÚBLICA DO": Exit Function
    If CodPais = "0779" Then Vinculo_Pais = "BAHAMAS, ILHAS": Exit Function
    If CodPais = "0809" Then Vinculo_Pais = "BAHREIN, ILHAS": Exit Function
    If CodPais = "0817" Then Vinculo_Pais = "BANGLADESH": Exit Function
    If CodPais = "0833" Then Vinculo_Pais = "BARBADOS": Exit Function
    If CodPais = "0850" Then Vinculo_Pais = "BELARUS": Exit Function
    If CodPais = "0876" Then Vinculo_Pais = "BÉLGICA": Exit Function
    If CodPais = "0884" Then Vinculo_Pais = "BELIZE": Exit Function
    If CodPais = "2291" Then Vinculo_Pais = "BENIN": Exit Function
    If CodPais = "0906" Then Vinculo_Pais = "BERMUDAS": Exit Function
    If CodPais = "0973" Then Vinculo_Pais = "BOLÍVIA": Exit Function
    If CodPais = "0981" Then Vinculo_Pais = "BÓSNIA-HERZEGOVINA": Exit Function
    If CodPais = "1015" Then Vinculo_Pais = "BOTSUANA": Exit Function
    If CodPais = "1058" Then Vinculo_Pais = "BRASIL": Exit Function
    If CodPais = "1082" Then Vinculo_Pais = "BRUNEI": Exit Function
    If CodPais = "1112" Then Vinculo_Pais = "BULGÁRIA, REPÚBLICA DA": Exit Function
    If CodPais = "0310" Then Vinculo_Pais = "BURKINA FASO": Exit Function
    If CodPais = "1155" Then Vinculo_Pais = "BURUNDI": Exit Function
    If CodPais = "1198" Then Vinculo_Pais = "BUTÃO": Exit Function
    If CodPais = "1279" Then Vinculo_Pais = "CABO VERDE, REPÚBLICA DE": Exit Function
    If CodPais = "1457" Then Vinculo_Pais = "CAMARÕES": Exit Function
    If CodPais = "1414" Then Vinculo_Pais = "CAMBOJA": Exit Function
    If CodPais = "1490" Then Vinculo_Pais = "CANADÁ": Exit Function
    If CodPais = "1504" Then Vinculo_Pais = "CANAL, ILHAS DO (JERSEY E GUERNSEY)": Exit Function
    If CodPais = "1511" Then Vinculo_Pais = "CANÁRIAS, ILHAS": Exit Function
    If CodPais = "1546" Then Vinculo_Pais = "CATAR": Exit Function
    If CodPais = "1376" Then Vinculo_Pais = "CAYMAN, ILHAS": Exit Function
    If CodPais = "1538" Then Vinculo_Pais = "CAZAQUISTÃO, REPÚBLICA DO": Exit Function
    If CodPais = "7889" Then Vinculo_Pais = "CHADE": Exit Function
    If CodPais = "1589" Then Vinculo_Pais = "CHILE": Exit Function
    If CodPais = "1600" Then Vinculo_Pais = "CHINA, REPÚBLICA POPULAR DA": Exit Function
    If CodPais = "1635" Then Vinculo_Pais = "CHIPRE": Exit Function
    If CodPais = "5118" Then Vinculo_Pais = "CHRISTMAS, ILHA (NAVIDAD)": Exit Function
    If CodPais = "7412" Then Vinculo_Pais = "CINGAPURA": Exit Function
    If CodPais = "1651" Then Vinculo_Pais = "COCOS (KEELING), ILHAS": Exit Function
    If CodPais = "1694" Then Vinculo_Pais = "COLÔMBIA": Exit Function
    If CodPais = "1732" Then Vinculo_Pais = "COMORES, ILHAS": Exit Function
    If CodPais = "8885" Then Vinculo_Pais = "CONGO, REPÚBLICA DEMOCRÁTICA DO": Exit Function
    If CodPais = "1775" Then Vinculo_Pais = "CONGO, REPÚBLICA DO": Exit Function
    If CodPais = "1830" Then Vinculo_Pais = "COOK, ILHAS": Exit Function
    If CodPais = "1872" Then Vinculo_Pais = "CORÉIA, REP. POP. DEMOCRÁTICA DA": Exit Function
    If CodPais = "1902" Then Vinculo_Pais = "CORÉIA, REPÚBLICA DA": Exit Function
    If CodPais = "1937" Then Vinculo_Pais = "COSTA DO MARFIM": Exit Function
    If CodPais = "1961" Then Vinculo_Pais = "COSTA RICA": Exit Function
    If CodPais = "1988" Then Vinculo_Pais = "COVEITE": Exit Function
    If CodPais = "1953" Then Vinculo_Pais = "CROÁCIA, REPÚBLICA DA": Exit Function
    If CodPais = "1996" Then Vinculo_Pais = "CUBA": Exit Function
    If CodPais = "2321" Then Vinculo_Pais = "DINAMARCA": Exit Function
    If CodPais = "7838" Then Vinculo_Pais = "DJIBUTI": Exit Function
    If CodPais = "2356" Then Vinculo_Pais = "DOMINICA, ILHA": Exit Function
    If CodPais = "2402" Then Vinculo_Pais = "EGITO": Exit Function
    If CodPais = "6874" Then Vinculo_Pais = "EL SALVADOR": Exit Function
    If CodPais = "2445" Then Vinculo_Pais = "EMIRADOS ÁRABES UNIDOS": Exit Function
    If CodPais = "2399" Then Vinculo_Pais = "EQUADOR": Exit Function
    If CodPais = "2437" Then Vinculo_Pais = "ERITRÉIA": Exit Function
    If CodPais = "6289" Then Vinculo_Pais = "ESCÓCIA": Exit Function
    If CodPais = "2470" Then Vinculo_Pais = "ESLOVACA, REPÚBLICA": Exit Function
    If CodPais = "2461" Then Vinculo_Pais = "ESLOVÊNIA, REPÚBLICA DA": Exit Function
    If CodPais = "2453" Then Vinculo_Pais = "ESPANHA": Exit Function
    If CodPais = "2496" Then Vinculo_Pais = "ESTADOS UNIDOS": Exit Function
    If CodPais = "2518" Then Vinculo_Pais = "ESTÔNIA, REPÚBLICA DA": Exit Function
    If CodPais = "2534" Then Vinculo_Pais = "ETIÓPIA": Exit Function
    If CodPais = "2550" Then Vinculo_Pais = "FALKLAND (ILHAS MALVINAS)": Exit Function
    If CodPais = "2593" Then Vinculo_Pais = "FEROE, ILHAS": Exit Function
    If CodPais = "8702" Then Vinculo_Pais = "FIJI": Exit Function
    If CodPais = "2674" Then Vinculo_Pais = "FILIPINAS": Exit Function
    If CodPais = "2712" Then Vinculo_Pais = "FINLÂNDIA": Exit Function
    If CodPais = "1619" Then Vinculo_Pais = "FORMOSA (TAIWAN)": Exit Function
    If CodPais = "2755" Then Vinculo_Pais = "FRANÇA": Exit Function
    If CodPais = "2810" Then Vinculo_Pais = "GABÃO": Exit Function
    If CodPais = "6289" Then Vinculo_Pais = "GALES, PAÍS DE": Exit Function
    If CodPais = "2852" Then Vinculo_Pais = "GÂMBIA": Exit Function
    If CodPais = "2895" Then Vinculo_Pais = "GANA": Exit Function
    If CodPais = "2917" Then Vinculo_Pais = "GEÓRGIA, REPÚBLICA DA": Exit Function
    If CodPais = "2933" Then Vinculo_Pais = "GIBRALTAR": Exit Function
    If CodPais = "6289" Then Vinculo_Pais = "GRÃ-BRETANHA": Exit Function
    If CodPais = "2976" Then Vinculo_Pais = "GRANADA": Exit Function
    If CodPais = "3018" Then Vinculo_Pais = "GRÉCIA": Exit Function
    If CodPais = "3050" Then Vinculo_Pais = "GROENLÂNDIA": Exit Function
    If CodPais = "3093" Then Vinculo_Pais = "GUADALUPE": Exit Function
    If CodPais = "3131" Then Vinculo_Pais = "GUAM": Exit Function
    If CodPais = "3174" Then Vinculo_Pais = "GUATEMALA": Exit Function
    If CodPais = "3379" Then Vinculo_Pais = "GUIANA": Exit Function
    If CodPais = "3255" Then Vinculo_Pais = "GUIANA FRANCESA": Exit Function
    If CodPais = "3298" Then Vinculo_Pais = "GUINÉ": Exit Function
    If CodPais = "3344" Then Vinculo_Pais = "GUINÉ-BISSAU": Exit Function
    If CodPais = "3310" Then Vinculo_Pais = "GUINÉ-EQUATORIAL": Exit Function
    If CodPais = "3417" Then Vinculo_Pais = "HAITI": Exit Function
    If CodPais = "5738" Then Vinculo_Pais = "HOLANDA (PAÍSES BAIXOS)": Exit Function
    If CodPais = "3450" Then Vinculo_Pais = "HONDURAS": Exit Function
    If CodPais = "3514" Then Vinculo_Pais = "HONG KONG, REGIÃO ADM. ESPECIAL": Exit Function
    If CodPais = "3557" Then Vinculo_Pais = "HUNGRIA, REPÚBLICA DA": Exit Function
    If CodPais = "3573" Then Vinculo_Pais = "IÊMEN": Exit Function
    If CodPais = "3611" Then Vinculo_Pais = "ÍNDIA": Exit Function
    If CodPais = "3654" Then Vinculo_Pais = "INDONÉSIA": Exit Function
    If CodPais = "6289" Then Vinculo_Pais = "INGLATERRA": Exit Function
    If CodPais = "3727" Then Vinculo_Pais = "IRÃ, REPÚBLICA ISLÂMICA DO": Exit Function
    If CodPais = "3697" Then Vinculo_Pais = "IRAQUE": Exit Function
    If CodPais = "3751" Then Vinculo_Pais = "IRLANDA": Exit Function
    If CodPais = "6289" Then Vinculo_Pais = "IRLANDA DO NORTE": Exit Function
    If CodPais = "3794" Then Vinculo_Pais = "ISLÂNDIA": Exit Function
    If CodPais = "3832" Then Vinculo_Pais = "ISRAEL": Exit Function
    If CodPais = "3867" Then Vinculo_Pais = "ITÁLIA": Exit Function
    If CodPais = "3883" Then Vinculo_Pais = "IUGOSLÁVIA, REPÚBLICA FED. DA": Exit Function
    If CodPais = "3913" Then Vinculo_Pais = "JAMAICA": Exit Function
    If CodPais = "3999" Then Vinculo_Pais = "JAPÃO": Exit Function
    If CodPais = "3964" Then Vinculo_Pais = "JOHNSTON, ILHAS": Exit Function
    If CodPais = "4030" Then Vinculo_Pais = "JORDÂNIA": Exit Function
    If CodPais = "4111" Then Vinculo_Pais = "KIRIBATI": Exit Function
    If CodPais = "4200" Then Vinculo_Pais = "LAOS, REP. POP. DEMOCRÁTICA DO": Exit Function
    If CodPais = "4235" Then Vinculo_Pais = "LEBUAN": Exit Function
    If CodPais = "4260" Then Vinculo_Pais = "LESOTO": Exit Function
    If CodPais = "4278" Then Vinculo_Pais = "LETÔNIA, REPÚBLICA DA": Exit Function
    If CodPais = "4316" Then Vinculo_Pais = "LÍBANO": Exit Function
    If CodPais = "4340" Then Vinculo_Pais = "LIBÉRIA": Exit Function
    If CodPais = "4383" Then Vinculo_Pais = "LÍBIA": Exit Function
    If CodPais = "4405" Then Vinculo_Pais = "LIECHTENSTEIN": Exit Function
    If CodPais = "4421" Then Vinculo_Pais = "LITUÂNIA, REPÚBLICA DA": Exit Function
    If CodPais = "4456" Then Vinculo_Pais = "LUXEMBURGO": Exit Function
    If CodPais = "4472" Then Vinculo_Pais = "MACAU": Exit Function
    If CodPais = "4499" Then Vinculo_Pais = "MACEDÔNIA": Exit Function
    If CodPais = "4502" Then Vinculo_Pais = "MADAGASCAR": Exit Function
    If CodPais = "4525" Then Vinculo_Pais = "MADEIRA, ILHA DA": Exit Function
    If CodPais = "4553" Then Vinculo_Pais = "MALÁSIA": Exit Function
    If CodPais = "4588" Then Vinculo_Pais = "MALAVI": Exit Function
    If CodPais = "4618" Then Vinculo_Pais = "MALDIVAS": Exit Function
    If CodPais = "4642" Then Vinculo_Pais = "MÁLI": Exit Function
    If CodPais = "4677" Then Vinculo_Pais = "MALTA": Exit Function
    If CodPais = "3595" Then Vinculo_Pais = "MAN, ILHAS": Exit Function
    If CodPais = "4723" Then Vinculo_Pais = "MARIANAS DO NORTE": Exit Function
    If CodPais = "4740" Then Vinculo_Pais = "MARROCOS": Exit Function
    If CodPais = "4766" Then Vinculo_Pais = "MARSHALL, ILHAS": Exit Function
    If CodPais = "4774" Then Vinculo_Pais = "MARTINICA": Exit Function
    If CodPais = "4855" Then Vinculo_Pais = "MAURÍCIO": Exit Function
    If CodPais = "4880" Then Vinculo_Pais = "MAURITÂNIA": Exit Function
    If CodPais = "4936" Then Vinculo_Pais = "MÉXICO": Exit Function
    If CodPais = "0930" Then Vinculo_Pais = "MIANMAR (BIRMÂNIA)": Exit Function
    If CodPais = "4995" Then Vinculo_Pais = "MICRONÉSIA": Exit Function
    If CodPais = "4901" Then Vinculo_Pais = "MIDWAY, ILHAS": Exit Function
    If CodPais = "5053" Then Vinculo_Pais = "MOÇAMBIQUE": Exit Function
    If CodPais = "4944" Then Vinculo_Pais = "MOLDÁVIA, REPÚBLICA DA": Exit Function
    If CodPais = "4952" Then Vinculo_Pais = "MÔNACO": Exit Function
    If CodPais = "4979" Then Vinculo_Pais = "MONGÓLIA": Exit Function
    If CodPais = "5010" Then Vinculo_Pais = "MONTSERRAT, ILHAS": Exit Function
    If CodPais = "5070" Then Vinculo_Pais = "NAMÍBIA": Exit Function
    If CodPais = "5088" Then Vinculo_Pais = "NAURU": Exit Function
    If CodPais = "5177" Then Vinculo_Pais = "NEPAL": Exit Function
    If CodPais = "5215" Then Vinculo_Pais = "NICARÁGUA": Exit Function
    If CodPais = "5258" Then Vinculo_Pais = "NIGER": Exit Function
    If CodPais = "5282" Then Vinculo_Pais = "NIGÉRIA": Exit Function
    If CodPais = "5312" Then Vinculo_Pais = "NIUE, ILHA": Exit Function
    If CodPais = "5355" Then Vinculo_Pais = "NORFOLK, ILHA": Exit Function
    If CodPais = "5380" Then Vinculo_Pais = "NORUEGA": Exit Function
    If CodPais = "5428" Then Vinculo_Pais = "NOVA CALEDÔNIA": Exit Function
    If CodPais = "5487" Then Vinculo_Pais = "NOVA ZELÂNDIA": Exit Function
    If CodPais = "5568" Then Vinculo_Pais = "OMÃ": Exit Function
    If CodPais = "5738" Then Vinculo_Pais = "PAÍSES BAIXOS (HOLANDA)": Exit Function
    If CodPais = "5754" Then Vinculo_Pais = "PALAU": Exit Function
    If CodPais = "5800" Then Vinculo_Pais = "PANAMÁ": Exit Function
    If CodPais = "5452" Then Vinculo_Pais = "PAPUA NOVA GUINÉ": Exit Function
    If CodPais = "5762" Then Vinculo_Pais = "PAQUISTÃO": Exit Function
    If CodPais = "5860" Then Vinculo_Pais = "PARAGUAI": Exit Function
    If CodPais = "5894" Then Vinculo_Pais = "PERU": Exit Function
    If CodPais = "5932" Then Vinculo_Pais = "PITCAIRN, ILHA": Exit Function
    If CodPais = "5991" Then Vinculo_Pais = "POLINÉSIA FRANCESA": Exit Function
    If CodPais = "6033" Then Vinculo_Pais = "POLÔNIA, REPÚBLICA DA": Exit Function
    If CodPais = "6114" Then Vinculo_Pais = "PORTO RICO": Exit Function
    If CodPais = "6076" Then Vinculo_Pais = "PORTUGAL": Exit Function
    If CodPais = "6238" Then Vinculo_Pais = "QUÊNIA": Exit Function
    If CodPais = "6254" Then Vinculo_Pais = "QUIRGUIZ, REPÚBLICA": Exit Function
    If CodPais = "6289" Then Vinculo_Pais = "REINO UNIDO": Exit Function
    If CodPais = "6408" Then Vinculo_Pais = "REPÚBLICA CENTRO-AFRICANA": Exit Function
    If CodPais = "6475" Then Vinculo_Pais = "REPÚBLICA DOMINICANA": Exit Function
    If CodPais = "6602" Then Vinculo_Pais = "REUNIÃO, ILHA": Exit Function
    If CodPais = "6700" Then Vinculo_Pais = "ROMÊNIA": Exit Function
    If CodPais = "6750" Then Vinculo_Pais = "RUANDA": Exit Function
    If CodPais = "6769" Then Vinculo_Pais = "RÚSSIA": Exit Function
    If CodPais = "6858" Then Vinculo_Pais = "SAARA OCIDENTAL": Exit Function
    If CodPais = "6777" Then Vinculo_Pais = "SALOMÃO, ILHAS": Exit Function
    If CodPais = "6904" Then Vinculo_Pais = "SAMOA": Exit Function
    If CodPais = "6912" Then Vinculo_Pais = "SAMOA AMERICANA": Exit Function
    If CodPais = "6971" Then Vinculo_Pais = "SAN MARINO": Exit Function
    If CodPais = "7102" Then Vinculo_Pais = "SANTA HELENA": Exit Function
    If CodPais = "7153" Then Vinculo_Pais = "SANTA LÚCIA": Exit Function
    If CodPais = "6955" Then Vinculo_Pais = "SÃO CRISTÓVÃO E NEVES": Exit Function
    If CodPais = "7005" Then Vinculo_Pais = "SÃO PEDRO E MIQUELON": Exit Function
    If CodPais = "7200" Then Vinculo_Pais = "SÃO TOMÉ E PRÍNCIPE, ILHAS": Exit Function
    If CodPais = "7056" Then Vinculo_Pais = "SÃO VICENTE E GRANADINAS": Exit Function
    If CodPais = "7285" Then Vinculo_Pais = "SENEGAL": Exit Function
    If CodPais = "7358" Then Vinculo_Pais = "SERRA LEOA": Exit Function
    If CodPais = "7315" Then Vinculo_Pais = "SEYCHELLES": Exit Function
    If CodPais = "7447" Then Vinculo_Pais = "SÍRIA, REPÚBLICA ÁRABE DA": Exit Function
    If CodPais = "7480" Then Vinculo_Pais = "SOMÁLIA": Exit Function
    If CodPais = "7501" Then Vinculo_Pais = "SRI LANKA": Exit Function
    If CodPais = "7544" Then Vinculo_Pais = "SUAZILÂNDIA": Exit Function
    If CodPais = "7595" Then Vinculo_Pais = "SUDÃO": Exit Function
    If CodPais = "7641" Then Vinculo_Pais = "SUÉCIA": Exit Function
    If CodPais = "7676" Then Vinculo_Pais = "SUÍÇA": Exit Function
    If CodPais = "7706" Then Vinculo_Pais = "SURINAME": Exit Function
    If CodPais = "7722" Then Vinculo_Pais = "TADJIQUISTÃO": Exit Function
    If CodPais = "7765" Then Vinculo_Pais = "TAILÂNDIA": Exit Function
    If CodPais = "7803" Then Vinculo_Pais = "TANZÂNIA, REPÚBLICA UNIDA DA": Exit Function
    If CodPais = "7919" Then Vinculo_Pais = "TCHECA, REPÚBLICA": Exit Function
    If CodPais = "7820" Then Vinculo_Pais = "TERRITÓRIO BRITÂNICO OC. ÍNDICO": Exit Function
    If CodPais = "7951" Then Vinculo_Pais = "TIMOR LESTE": Exit Function
    If CodPais = "8001" Then Vinculo_Pais = "TOGO": Exit Function
    If CodPais = "8109" Then Vinculo_Pais = "TONGA": Exit Function
    If CodPais = "8052" Then Vinculo_Pais = "TOQUELAU, ILHAS": Exit Function
    If CodPais = "8150" Then Vinculo_Pais = "TRINIDAD E TOBAGO": Exit Function
    If CodPais = "8206" Then Vinculo_Pais = "TUNÍSIA": Exit Function
    If CodPais = "8230" Then Vinculo_Pais = "TURCAS E CAICOS, ILHAS": Exit Function
    If CodPais = "8249" Then Vinculo_Pais = "TURCOMENISTÃO, REPÚBLICA DO": Exit Function
    If CodPais = "8273" Then Vinculo_Pais = "TURQUIA": Exit Function
    If CodPais = "8281" Then Vinculo_Pais = "TUVALU": Exit Function
    If CodPais = "8311" Then Vinculo_Pais = "UCRÂNIA": Exit Function
    If CodPais = "8338" Then Vinculo_Pais = "UGANDA": Exit Function
    If CodPais = "8451" Then Vinculo_Pais = "URUGUAI": Exit Function
    If CodPais = "8478" Then Vinculo_Pais = "UZBEQUISTÃO, REPÚBLICA DO": Exit Function
    If CodPais = "5517" Then Vinculo_Pais = "VANUATU": Exit Function
    If CodPais = "8486" Then Vinculo_Pais = "VATICANO, ESTADO DA CIDADE DO": Exit Function
    If CodPais = "8508" Then Vinculo_Pais = "VENEZUELA": Exit Function
    If CodPais = "8583" Then Vinculo_Pais = "VIETNÃ": Exit Function
    If CodPais = "8630" Then Vinculo_Pais = "VIRGENS, ILHAS (BRITÂNICAS)": Exit Function
    If CodPais = "8664" Then Vinculo_Pais = "VIRGENS, ILHAS (E.U.A.)": Exit Function
    If CodPais = "8737" Then Vinculo_Pais = "WAKE, ILHA": Exit Function
    If CodPais = "8753" Then Vinculo_Pais = "WALLIS E FUTUNA, ILHAS": Exit Function
    If CodPais = "8907" Then Vinculo_Pais = "ZÂMBIA": Exit Function
    If CodPais = "6653" Then Vinculo_Pais = "ZIMBÁBUE": Exit Function
    If CodPais = "8958" Then Vinculo_Pais = "ZONA DO CANAL DO PANAMÁ": Exit Function
    Vinculo_Pais = "Não Cadastrado": Exit Function
End Function
Public Function Padrao_Profissao(ByVal LstObj As Object, ByVal Forms As Form)
    LstObj.AddItem ("ACABADOR DE EMBALAGENS (FLEXÍVEIS E CARTOTÉCNICAS)")
    LstObj.AddItem ("ACABADOR DE SUPERFÍCIES DE CONCRETO")
    LstObj.AddItem ("ACOUGUEIRO")
    LstObj.AddItem ("ADMINISTRADOR DE BANCO DE DADOS E DE SISTEMAS COMPUTACIONAIS")
    LstObj.AddItem ("ADMINISTRADOR DE FUNDOS E CARTEIRAS DE INVESTIMENTO")
    LstObj.AddItem ("ADVOGADO CONTRATUALISTA")
    LstObj.AddItem ("ADVOGADO DA UNIÃO")
    LstObj.AddItem ("ADVOGADO EMPRESARIAL-ADVOGADO DE EMPRESA")
    LstObj.AddItem ("ADVOGADO TRABALHISTA-ADVOGADO (DIREITO DO TRABALHO)")
    LstObj.AddItem ("ADVOGADO TRIBUTARISTA")
    LstObj.AddItem ("ADVOGADOS (DIREITO ELETRÔNICO)")
    LstObj.AddItem ("AFINADOR DE INSTRUMENTOS MUSICAIS")
    LstObj.AddItem ("AGENTE DE DIREITOS AUTORAIS")
    LstObj.AddItem ("AGENTE DE HIGIENE E SEGURANÇA")
    LstObj.AddItem ("AGENTE DE MANOBRA E DOCAGEM")
    LstObj.AddItem ("AGENTE DE POLÍCIA FEDERAL")
    LstObj.AddItem ("AGENTE DE PÁTIO-AGENTE DE ESTAÇÃO (MANOBRAS)")
    LstObj.AddItem ("AGENTE DE RECRUTAMENTO E SELEÇÃO")
    LstObj.AddItem ("AGENTE DE TRANSPORTE E TRÂNSITO-AGENTE DE TRÂNSITO")
    LstObj.AddItem ("AGENTE FISCAL METROLÓGICO")
    LstObj.AddItem ("AGENTE TÉCNICO DE OPERAÇÃO NA CAPTAÇÃO, TRATAMENTO E DISTRIBUIÇÃO DE ÁGUA")
    LstObj.AddItem ("AJUDANTE DE CARVOARIA")
    LstObj.AddItem ("AJUDANTE DE DESPACHANTE ALFANDEGÁRIO-AJUDANTE DE DESPACHANTE ADUANEIRO")
    LstObj.AddItem ("AJUDANTE DE DESTILAÇÃO DE AMÔNIA-OPERADOR DE DESTILAÇÃO E SUBPRODUTOS")
    LstObj.AddItem ("AJUDANTE DE EVAPORADOR NA DESTILAÇÃO-OPERADOR DE EVAPORADOR NA DESTILAÇÃO")
    LstObj.AddItem ("AJUDANTE DE OPERADOR DE GÁS-OPERADOR DE INSTALAÇÃO DE EXTRAÇÃO")
    LstObj.AddItem ("AJUSTADOR FERRAMENTEIRO")
    LstObj.AddItem ("AJUSTADOR MECÂNICO (USINAGEM EM BANCADA E EM MÁQUINAS-FERRAMENTAS)")
    LstObj.AddItem ("AJUSTADOR NAVAL (REPARO E CONSTRUÇÃO)")
    LstObj.AddItem ("ALINHADOR DE PNEUS")
    LstObj.AddItem ("ALMOXARIFE")
    LstObj.AddItem ("ALVEJADOR (TECIDOS)-OPERADOR DE MÁQUINAS DE COZINHAMENTO E ALVEJAMENTO")
    LstObj.AddItem ("AMOLADOR DE GUARNIÇÃO-NA FABRICAÇÃO TÊXTIL")
    LstObj.AddItem ("AMOLADOR DE SERRAS")
    LstObj.AddItem ("AMOSTRADOR GANULADOS")
    LstObj.AddItem ("AMPOLEIRO (JARRAS E GARRAFAS TÉRMICAS)-OPERADOR DE MÁQUINA EXTRUSORA")
    LstObj.AddItem ("ANALISTA DE APLICATIVO BÁSICO (SOFTWARE)")
    LstObj.AddItem ("ANALISTA DE COBRANÇA (INSTITUIÇÕES FINANCEIRAS)")
    LstObj.AddItem ("ANALISTA DE CRÉDITO (INSTITUIÇÕES FINANCEIRAS)")
    LstObj.AddItem ("ANALISTA DE CRÉDITO RURAL")
    LstObj.AddItem ("ANALISTA DE CÂMBIO")
    LstObj.AddItem ("ANALISTA DE EXPORTAÇÃO E IMPORTAÇÃO")
    LstObj.AddItem ("ANALISTA DE LEASING")
    LstObj.AddItem ("ANALISTA DE PRODUTOS BANCÁRIOS")
    LstObj.AddItem ("ANALISTA DE RECURSOS HUMANOS-ANALISTA DE CARGOS E SALÁRIOS")
    LstObj.AddItem ("ANALISTA DE SISTEMAS DE AUTOMAÇÃO")
    LstObj.AddItem ("ANALISTA DE SUPORTE DE REDE")
    LstObj.AddItem ("ANALISTA DE SUPORTE TÉCNICO")
    LstObj.AddItem ("ANALISTA DE TELECOMUNICAÇÃO")
    LstObj.AddItem ("ANALISTA FINANCEIRO (INSTITUIÇÕES FINANCEIRAS)")
    LstObj.AddItem ("APLICADOR DE ISOLANTE (COBERTURAS)-APLICADOR DE ASFALTO IMPERMEABILIZANTE")
    LstObj.AddItem ("APONTADOR")
    LstObj.AddItem ("APRESENTADOR DE CIRCO-ANIMADOR DE CIRCO")
    LstObj.AddItem ("APRESENTADOR DE EVENTOS-ANIMADOR DE EVENTOS")
    LstObj.AddItem ("APRESENTADOR DE PROGRAMAS DE RÁDIO-ANIMADOR DE RÁDIO")
    LstObj.AddItem ("APRESENTADOR DE RÁDIO E TELEVISÃO-ÂNCORA DE RÁDIO E TELEVISÃO")
    LstObj.AddItem ("APRESENTADOR DE TELEJORNAL")
    LstObj.AddItem ("ARBITRO DESPORTIVO")
    LstObj.AddItem ("ARMADOR DE ESTRUTURA DE CONCRETO")
    LstObj.AddItem ("ARQUEÓLOGO")
    LstObj.AddItem ("ARQUITETO DE INTERIORES")
    LstObj.AddItem ("ARQUIVISTA DE DOCUMENTOS-ARQUIVADOR")
    LstObj.AddItem ("ARQUIVISTA PESQUISADOR(JORNALISMO)")
    LstObj.AddItem ("ARREMATADEIRA")
    LstObj.AddItem ("ARTISTA DE LIRA")
    LstObj.AddItem ("ARTÍFICE DE SERRA-OPERADOR DE SERRAS NO DESDOBRAMENTO DE MADEIRA")
    LstObj.AddItem ("ASSENTADOR DE MANILHAS")
    LstObj.AddItem ("ASSESSOR DE IMPRENSA")
    LstObj.AddItem ("ASSISTENTE DE COREOGRAFIA")
    LstObj.AddItem ("ASSISTENTE DE GERENTE DE PESQUISA DE MERCADO")
    LstObj.AddItem ("ASSISTENTE DE LABORATÓRIO INDUSTRIAL")
    LstObj.AddItem ("ASSISTENTE DE VENDAS")
    LstObj.AddItem ("ASSISTENTE TÉCNICO ADMINISTRATIVO")
    LstObj.AddItem ("ASSISTENTE TÉCNICO DE SEGUROS-ASSISTENTE DE ANALISTA DE PRODUTOS")
    LstObj.AddItem ("ASSITENTE JURÍDICO")
    LstObj.AddItem ("ASTRÔNOMO")
    LstObj.AddItem ("ATENDENTE DE AGÊNCIA")
    LstObj.AddItem ("ATENDENTE DE ASSITENTE SOCIAL-ASSISTENTE SOCIAL")
    LstObj.AddItem ("ATENDENTE DE FARMÁCIA-BALCONISTA-AJUDANTE DE FARMÁCIA")
    LstObj.AddItem ("ATENDENTE DE JUDICIÁRIO")
    LstObj.AddItem ("ATENDENTE DE LAVANDERIA")
    LstObj.AddItem ("ATENDENTE EM AGÊNCIA DE CORREIOS")
    LstObj.AddItem ("ATUÁRIO")
    LstObj.AddItem ("AUDITOR FISCAL DA PREVIDÊNCIA SOCIAL")
    LstObj.AddItem ("AUDITOR FISCAL DA RECEITA FEDERAL")
    LstObj.AddItem ("AUDITOR FISCAL DO TRABALHO")
    LstObj.AddItem ("AUXILIAR ADMINISTRATIVO")
    LstObj.AddItem ("AUXILIAR DE CARTÓRIO")
    LstObj.AddItem ("AUXILIAR DE COSTUREIRA (NO ACABAMENTO)-OPERADOR DE MÁQUINA DE COSTURA")
    LstObj.AddItem ("AUXILIAR DE DENTISTA")
    LstObj.AddItem ("AUXILIAR DE DESGASEIFICAÇÃO-OPERADOR DE DESGASEIFICAÇÃO")
    LstObj.AddItem ("AUXILIAR DE ENFERMAGEM OCUPACIONAL")
    LstObj.AddItem ("AUXILIAR DE ESCRITORIO")
    LstObj.AddItem ("AUXILIAR DE FARMÁCIA DE MANIPULAÇÃO")
    LstObj.AddItem ("AUXILIAR DE FATURAMENTO")
    LstObj.AddItem ("AUXILIAR DE JUDICIÁRIO")
    LstObj.AddItem ("AUXILIAR DE LABORATÓRIO DE ANÁLISES CLÍNICAS")
    LstObj.AddItem ("AUXILIAR DE LABORATÓRIO DE ANÁLISES FÍSICO-QUÍMICAS")
    LstObj.AddItem ("AUXILIAR DE LABORATÓRIO DE IMUNOBIOLÓGICOS")
    LstObj.AddItem ("AUXILIAR DE LAVANDERIA")
    LstObj.AddItem ("AUXILIAR DE LINHA DE PRODUÇÃO")
    LstObj.AddItem ("AUXILIAR DE MAQUINISTA DE TREM-AJUDANTE DE MAQUINISTA DE TREM")
    LstObj.AddItem ("AUXILIAR DE PESSOAL-APONTADOR DE CARTÕES DE PONTO")
    LstObj.AddItem ("AUXILIAR DE PROCESSAMENTO DE FUMO")
    LstObj.AddItem ("AUXILIAR DE PRODUÇÃO FARMACÊUTICA-AJUDANTE DE LABORATÓRIO")
    LstObj.AddItem ("AUXILIAR DE PRÓTESE DENTÁRIA")
    LstObj.AddItem ("AUXILIAR DE RADIOLOGIA (REVELAÇÃO FOTOGRÁFICA)")
    LstObj.AddItem ("AUXILIAR DE SAÚDE MARÍTIMO-AUXILIAR DE SAÚDE (NAVEGAÇÃO MARÍTIMA)")
    LstObj.AddItem ("AUXILIAR DE SERVIÇOS BIBLIOTECÁRIOS")
    LstObj.AddItem ("AUXILIAR EM HEMOTRANSFUSÃO")
    LstObj.AddItem ("AUXILIAR JURÍDICO-AUXILIAR DE SERVIÇOS JURÍDICOS")
    LstObj.AddItem ("AUXILIAR NA FABRICAÇÃO DE CIGARROS E CIGARRILHAS-OPERADOR DE MÁQUINA")
    LstObj.AddItem ("AUXILIAR TÉCNICO DE SEGUROS-AUXILIAR DE SEGUROS")
    LstObj.AddItem ("AUXILIAR TÉCNICO EM LABORATÓRIO DE FARMÁCIA-AUXILIAR TÉCNICO DE MANIPULAÇÃO")
    LstObj.AddItem ("AUXILIAR TÉCNICO EM PATOLOGIA CLÍNICA-ASSISTENTE TÉCNICO DE LABORATÓRIO")
    LstObj.AddItem ("AUXILIAR-AJUDANTE DE OPERADOR DE MÁQUINAS DE LAVAR FIBRAS,FIOS,TECIDOS,PEÇAS")
    LstObj.AddItem ("AVALIADOR DE PRODUTOS DO MEIO DE COMUNICAÇÃO")
    LstObj.AddItem ("AVALIADOR DE PROPRIEDADE")
    LstObj.AddItem ("AVALIADOR FÍSICO-ORIENTADOR FISIOCORPORAL")
    LstObj.AddItem ("BALANCEADOR")
    LstObj.AddItem ("BAMBURISTA-OPERADOR DE BAMBURY")
    LstObj.AddItem ("BANHISTA DE ANIMAIS DOMÉSTICOS")
    LstObj.AddItem ("BARBANTEIRO-OPERADOR DE MÁQUINA DE CORDOALHA")
    LstObj.AddItem ("BARBEIRO")
    LstObj.AddItem ("BILHETEIRO (ESTAÇÕES DE METRÔ, FERROVIÁRIAS E ASSEMELHADAS)")
    LstObj.AddItem ("BILHETEIRO DE TRANSPORTES COLETIVOS-AGENTE OPERACIONAL DE ESTAÇÃO")
    LstObj.AddItem ("BILHETEIRO NO SERVIÇO DE DIVERSÕES-BILHETEIRO DE CINEMA")
    LstObj.AddItem ("BIOENGENHEIRO")
    LstObj.AddItem ("BIOTECNOLOGISTA")
    LstObj.AddItem ("BOBINADOR ELETRICISTA, A MÃO-AUXILIAR DE BOBINAGEM, A MÃO")
    LstObj.AddItem ("BOMBEADOR (REFINAÇÃO DE PETRÓLEO)-OPERADOR DE TRANSFERÊNCIA E ESTOCAGEM")
    LstObj.AddItem ("BOMBEIRO DE AEROPORTO-BOMBEIRO DE AERÓDROMO")
    LstObj.AddItem ("BOMBEIRO DE SEGURANÇA DO TRABALHO-AGENTE DE INVESTIGAÇÃO DE INCÊNDIO")
    LstObj.AddItem ("BONELEIRO")
    LstObj.AddItem ("BORDADOR, A MÁQUINA-AUXILIAR DE OPERADOR DE MÁQUINA DE BORDAR")
    LstObj.AddItem ("BRANQUEADOR DE PASTA DE CELULOSE PARA FABRICAÇÃO DE PAPEL-OPERADOR DE BRANQUE")
    LstObj.AddItem ("BRAÇAL (LINHA DE PRODULÇÃO)")
    LstObj.AddItem ("CABELEIREIRO UNISSEX")
    LstObj.AddItem ("CABINEIRO-OPERADOR DE EQUIPAMENTO DE SECAGEM DE PINTURA")
    LstObj.AddItem ("CABLEADOR-OPERADOR DE MÁQUINA DE CABLEAR")
    LstObj.AddItem ("CABO BOMBEIRO MILITAR")
    LstObj.AddItem ("CABO DA POLÍCIA MILITAR")
    LstObj.AddItem ("CAIXA DE BANCO")
    LstObj.AddItem ("CAIXA NO SERVIÇO DE ALIMENTAÇÃO")
    LstObj.AddItem ("CALANDRISTA DE PAPEL-OPERADOR DE SUPERCALANDRA")
    LstObj.AddItem ("CALCETEIRO-ACAFELADOR")
    LstObj.AddItem ("CALCINADOR-OPERADOR DE CALCINAÇÃO (TRATAMENTO QUÍMICO E AFINS)")
    LstObj.AddItem ("CALCULISTA DE FOLHA DE PAGAMENTO-ANALISTA DE FOLHA DE PAGAMENTO")
    LstObj.AddItem ("CALDEIREIRO (CHAPAS DE COBRE)")
    LstObj.AddItem ("CAMAREIRO DE HOTEL-ARRUMADEIRA DE HOTEL")
    LstObj.AddItem ("CAMERAMAN (CINEMA)-OPERADOR DE CÂMERA DE TELEVISÃO")
    LstObj.AddItem ("CAPITÃO BOMBEIRO MILITAR-CAPITÃO DO CORPO DE BOMBEIROS MILITAR")
    LstObj.AddItem ("CAPITÃO DA POLÍCIA MILITAR")
    LstObj.AddItem ("CAPITÃO DE MANOBRA DA MARINHA MERCANTE")
    LstObj.AddItem ("CARBONIZADOR")
    LstObj.AddItem ("CARDISTA-OPERADOR DE CARDAS")
    LstObj.AddItem ("CARPINTEIRO (MINERAÇÃO)")
    LstObj.AddItem ("CARPINTEIRO (TELHADOS)-ARMADOR DE TELHADOS")
    LstObj.AddItem ("CARPINTEIRO DE CARRETAS")
    LstObj.AddItem ("CARPINTEIRO DE CARROCERIAS")
    LstObj.AddItem ("CARPINTEIRO DE FÔRMAS PARA CONCRETO-AJUSTADOR DE FÔRMAS (CONCRETO)")
    LstObj.AddItem ("CARPINTEIRO DE OBRAS-CARPINTEIRO (OBRAS)")
    LstObj.AddItem ("CARPINTEIRO DE PONTES-CARPINTEIRO DE OBRAS CIVIS DE ARTE")
    LstObj.AddItem ("CARPINTEIRO NAVAL (CONSTRUÇÃO DE PEQUENAS EMBARCAÇÕES)")
    LstObj.AddItem ("CARPINTEIRO NAVAL(ESTALEIROS)")
    LstObj.AddItem ("CARREGADOR (ARMAZÉM)")
    LstObj.AddItem ("CARRETEIRO (CAMINHONEIRO DE CAMINHÃO-CARRETA)")
    LstObj.AddItem ("CELOFANISTA NA FABRICAÇÃO DE CHARUTOS")
    LstObj.AddItem ("CEMENTADOR DE METAIS")
    LstObj.AddItem ("CENTRIFUGUISTA")
    LstObj.AddItem ("CENÓGRAFO CARNAVALESCO E FESTAS POPULARES")
    LstObj.AddItem ("CENÓGRAFO DE CINEMA")
    LstObj.AddItem ("CENÓGRAFO DE EVENTOS")
    LstObj.AddItem ("CENÓGRAFO DE TEATRO")
    LstObj.AddItem ("CENÓGRAFO DE TV")
    LstObj.AddItem ("CHAPA DE CAMINHÃO")
    LstObj.AddItem ("CHAPEADOR NAVAL-CALDEIREIRO EM ARSENAL")
    LstObj.AddItem ("CHAPISTA DE AVIÕES")
    LstObj.AddItem ("CHAPISTA DE VEÍCULOS")
    LstObj.AddItem ("CHAVEIRO-MONTADOR DE FECHADURAS")
    LstObj.AddItem ("CHEFE DE CONTABILIDADE (TÉCNICO)")
    LstObj.AddItem ("CHEFE DE ESTAÇÃO PORTUÁRIA-AGENTE DE ESTAÇÃO PORTUÁRIA")
    LstObj.AddItem ("CHEFE DE SERVIÇOS BANCÁRIOS")
    LstObj.AddItem ("CIENTISTA SOCIAL-CIENTISTA POLÍTICO")
    LstObj.AddItem ("CILINDRISTA (PETROQUÍMICA E AFINS)")
    LstObj.AddItem ("CILINDRISTA DE BORRACHA-CALANDRISTA DE BORRACHA")
    LstObj.AddItem ("CIMENTADOR (POÇOS DE PETRÓLEO)")
    LstObj.AddItem ("CIRURGIÃO DENTISTA-AUDITOR")
    LstObj.AddItem ("CLASSIFICADOR DE CHARUTOS")
    LstObj.AddItem ("CLASSIFICADOR DE COUROS")
    LstObj.AddItem ("CLASSIFICADOR DE MADEIRA NA INDÚSTRIA")
    LstObj.AddItem ("CLASSIFICADOR DE PELES")
    LstObj.AddItem ("CLASSIFICADOR DE SISAL-NO BENEFICIAMENTO")
    LstObj.AddItem ("CLASSIFICADOR E EMPILHADOR DE TIJOLOS REFRATÁRIOS-CLASSIFICADOR E EMPILHADOR")
    LstObj.AddItem ("CODIFICADOR DE DADOS")
    LstObj.AddItem ("COLOCADOR DE ASSOALHO-ASSOALHADOR")
    LstObj.AddItem ("COLORISTA DE PAPEL")
    LstObj.AddItem ("COMENTARISTA POLÍTICO")
    LstObj.AddItem ("COMISSÁRIO DE BORDO NO TRANSPORTE MARÍTIMO")
    LstObj.AddItem ("COMISSÁRIO DE TREM")
    LstObj.AddItem ("COMPENSADOR DE BANCO")
    LstObj.AddItem ("COMPOSITOR DE MÚSICA")
    LstObj.AddItem ("COMPRADOR-ARREMATADOR, NO COMÉRCIO")
    LstObj.AddItem ("COMPRADOR DE FUMO-CLASSIFICADOR DE FUMO")
    LstObj.AddItem ("COMPRESSORISTA DE AR-OPERADOR DE COMPRESSOR DE AR")
    LstObj.AddItem ("CONCRETEIRO")
    LstObj.AddItem ("CONDUTOR DE BATE-ESTACA-OPERADOR DE BATE-ESTACAS")
    LstObj.AddItem ("CONDUTOR DE BICICLETA NO TRANSPORTE DE MERCADORIAS")
    LstObj.AddItem ("CONDUTOR DE MÁQUINA CONTÍNUA DE EXTRAÇÃO-OPERADOR DE MÁQUINA DE EXTRAÇÃO")
    LstObj.AddItem ("CONDUTOR DE MÁQUINA DE PAPEL (FASE ÚMIDA)-OPERADOR DE MÁQUINA FABRICAR PAPEL")
    LstObj.AddItem ("CONDUTOR DE MÁQUINA DE SECAGEM DE CELULOSE")
    LstObj.AddItem ("CONDUTOR DE PROCESSOS ROBOTIZADOS DE PINTURA-OPERADOR DE PROCESSOS")
    LstObj.AddItem ("CONDUTOR DE VEÍCULOS A PEDAIS-CICLISTA DE CARGA")
    LstObj.AddItem ("CONDUTOR DE VEÍCULOS DE TRAÇÃO ANIMAL (RUAS E ESTRADAS)")
    LstObj.AddItem ("CONDUTOR EM FÁBRICA DE PAPEL-OPERADOR DE MÁQUINA DE FABRICAR PAPEL E PAPELÃO")
    LstObj.AddItem ("CONDUTOR MAQUINISTA FLUVIAL")
    LstObj.AddItem ("CONDUTOR MAQUINISTA MARÍTIMO")
    LstObj.AddItem ("CONFECCIONADOR DE ACORDEÃO")
    LstObj.AddItem ("CONFECCIONADOR DE ARTEFATOS DE COURO (EXCETO SAPATOS)")
    LstObj.AddItem ("CONFECCIONADOR DE CAIXAS DE PAPELÃO, A MÁQUINA")
    LstObj.AddItem ("CONFECCIONADOR DE CAIXAS DE PAPELÃO, A MÃO-CARTONAGEIRO, A MÃO")
    LstObj.AddItem ("CONFECCIONADOR DE CARIMBOS DE BORRACHA-CONFECCIONADOR DE CARIMBOS")
    LstObj.AddItem ("CONFECCIONADOR DE ESCOVAS, PINCÉIS E PRODUTOS SIMILARES (A MÃO)")
    LstObj.AddItem ("CONFECCIONADOR DE INSTRUMENTOS DE SOPRO (MADEIRA)")
    LstObj.AddItem ("CONFECCIONADOR DE INSTRUMENTOS DE SOPRO (METAL)")
    LstObj.AddItem ("CONFECCIONADOR DE PIANO")
    LstObj.AddItem ("CONFECCIONADOR DE PINCÉIS, ESCOVAS E VASSOURAS")
    LstObj.AddItem ("CONFECCIONADOR DE SACOS DE CELOFANE, A MÁQUINA-OPERADOR DE MÁQUINA DE CORTAR")
    LstObj.AddItem ("CONFECCIONADOR DE SACOS DE PAPEL")
    LstObj.AddItem ("CONFECCIONADOR DE TAMBORES (MÚSICA)-CONFECCIONADOR DE INSTRUMENTOS")
    LstObj.AddItem ("CONFECCIONADOR DE VELAS POR IMERSÃO")
    LstObj.AddItem ("CONFECCIONADOR DE ÓRGÃO")
    LstObj.AddItem ("CONFERENTE DE EXPORTAÇÃO")
    LstObj.AddItem ("CONFERENTE DE SERVIÇOS BANCÁRIOS")
    LstObj.AddItem ("CONFERENTE PORTUÁRIO")
    LstObj.AddItem ("CONFERENTE-EXPEDIDOR DE ROUPAS (LAVANDERIAS)")
    LstObj.AddItem ("CONSTRUTOR DE CENÁRIOS-CENOTÉCNICO (CINEMA, VÍDEO, TELEVISÃO, TEATRO )")
    LstObj.AddItem ("CONSULTOR CONTÁBIL(TÉCNICO)")
    LstObj.AddItem ("CONSULTOR DE TECNOLOGIA DA INFORMAÇÃO")
    LstObj.AddItem ("CONTATO PUBLICITÁRIO-AGENCIADOR DE PROPAGANDA")
    LstObj.AddItem ("CONTRAMESTRE DE CABOTAGEM")
    LstObj.AddItem ("CONTROLADOR DE ALMOXARIFADO")
    LstObj.AddItem ("CONTROLADOR DE CALDEIRA")
    LstObj.AddItem ("CONTROLADOR DE ENTRADA E SAÍDA-ANALISTA DE LOGÍSTICA (TÉCNICO DE NÍVEL MÉDIO)")
    LstObj.AddItem ("CONTROLADOR DE ESTATÍSTICA-AUXILIAR DE ESTATÍSTICA")
    LstObj.AddItem ("CONTROLADOR DE LAMINAÇÃO-OPERADOR DE LAMINADOR")
    LstObj.AddItem ("CONTROLADOR DE MÃO-DE-OBRA")
    LstObj.AddItem ("COORDENADOR DE OPERAÇÕES DE COMBATE À POLUIÇÃO NO MEIO AQUAVIÁRIO")
    LstObj.AddItem ("COORDENADOR PEDAGÓGICO-AUXILIAR DE COORDENAÇÃO DE ENSINO FUNDAMENTAL")
    LstObj.AddItem ("COPEIRO DE HOSPITAL")
    LstObj.AddItem ("COPEIRO DE RESTAURANTE")
    LstObj.AddItem ("COPIADOR DE CHAPA")
    LstObj.AddItem ("COPIADOR DE DOCUMENTOS-OPERADOR DE MÁQUINA COPIADORA (EXCETO GRAFICA)")
    LstObj.AddItem ("CORDEIRO-CONSERVADOR DE FACHADAS")
    LstObj.AddItem ("COREÓGRAFO BAILARINO")
    LstObj.AddItem ("CORONEL BOMBEIRO MILITAR-CORONEL DO CORPO DE BOMBEIROS MILITAR")
    LstObj.AddItem ("CORONEL DA POLÍCIA MILITAR")
    LstObj.AddItem ("CORRETOR DE FRETE")
    LstObj.AddItem ("CORRETOR DE IMÓVEIS-ASSESSOR IMOBILIÁRIO")
    LstObj.AddItem ("CORRETOR DE SEGUROS-SECURITÁRIO")
    LstObj.AddItem ("CORRETOR DE VALORES, ATIVOS FINANCEIROS, MERCADORIAS E DERIVATIVOS")
    LstObj.AddItem ("CORTADOR DE CALÇADOS, A MÃO (EXCETO SOLAS)")
    LstObj.AddItem ("CORTADOR DE CHARUTOS")
    LstObj.AddItem ("CORTADOR DE COURO NA FABRICAÇÃO DE CALÇADOS")
    LstObj.AddItem ("CORTADOR DE SOLAS, A MÁQUINA")
    LstObj.AddItem ("CORTADOR DE TAPETES-CORTADOR DE TAPEÇARIA")
    LstObj.AddItem ("CORTADOR OXIACETILÊNICO")
    LstObj.AddItem ("CORTADOR, A MÃO")
    LstObj.AddItem ("COSMOANALISTA-ASTRÓLOGO")
    LstObj.AddItem ("COSTURADOR DE ARTEFATOS DE COURO, A MÁQUINA (EXCETO ROUPAS E CALÇADOS)")
    LstObj.AddItem ("COSTUREIRO DE CALÇADOS A MÁQUINA-COSTURADOR DE CALÇADOS, A MÁQUINA")
    LstObj.AddItem ("COSTUREIRO DE COLCHÕES-COLCHOEIRO (CONFECÇÃO DE COLCHÕES)")
    LstObj.AddItem ("COSTUREIRO DE ROUPA DE COURO E PELE")
    LstObj.AddItem ("COSTUREIRO DE ROUPAS DE COURO E PELE, A MÁQUINA NA CONFECÇÃO EM SÉRIE")
    LstObj.AddItem ("COSTUREIRO NA CONFECÇÃO EM SÉRIE-AUXILIAR DE COSTURA")
    LstObj.AddItem ("COSTUREIRO, A MÁQUINA NA CONFECÇÃO EM SÉRIE")
    LstObj.AddItem ("COZINHADOR DE CARNES")
    LstObj.AddItem ("COZINHADOR DE PESCADO-OPERADOR DE MÁQUINA-NA INDUSTRIALIZAÇÃO DO PESCADO")
    LstObj.AddItem ("COZINHEIRO DE CERVEJA")
    LstObj.AddItem ("COZINHEIRO DE EMBARCAÇÕES-COZINHEIRO DE BORDO")
    LstObj.AddItem ("COZINHEIRO DO SERVIÇO DOMÉSTICO")
    LstObj.AddItem ("COZINHEIRO GERAL-COZINHEIRO DE RESTAURANTE")
    LstObj.AddItem ("COZINHEIRO HOSPITALAR-COZINHEIRO DE HOSPITAL")
    LstObj.AddItem ("COZINHEIRO INDUSTRIAL-COZINHEIRO DE RESTAURANTE DE INDÚSTRIA")
    LstObj.AddItem ("CRECHEIRA")
    LstObj.AddItem ("CRIADOR DE ANIMAIS PRODUTORES DE VENENO")
    LstObj.AddItem ("CRIADOR DE CAMARÕES-ARRAÇOADOR DE CAMARÕES")
    LstObj.AddItem ("CROCHETEIRO, A MÃO-CROCHETEIRO")
    LstObj.AddItem ("CRONOMETRISTA-APONTADOR DE TEMPO (PRODUÇÃO)")
    LstObj.AddItem ("CRÍTICO LITERÁRIO")
    LstObj.AddItem ("CUIDADOR DE PESSOAS IDOSAS E DEPENDENTES-CUIDADOR DE IDOSOS")
    LstObj.AddItem ("CUMIM-AUXILIAR DE GARÇOM, AUXILIAR DE MESA EM RESTAURANTES, HOTÉIS E OUTROS")
    LstObj.AddItem ("CUTELEIRO (NA FABRICAÇÃO)")
    LstObj.AddItem ("DANÇARINO")
    LstObj.AddItem ("DANÇARINOS POPULARES")
    LstObj.AddItem ("DATILÓGRAFO-OPERADOR DE MÁQUINA DE ESCREVER")
    LstObj.AddItem ("DECORADOR DE VIDRO A PINCEL")
    LstObj.AddItem ("DEFENSOR PÚBLICO-DEFENSOR PÚBLICO ESTADUAL, DEFENSOR PÚBLICO FEDERAL")
    LstObj.AddItem ("DEFUMADOR DE PESCADOS")
    LstObj.AddItem ("DEGUSTADOR DE CHARUTOS")
    LstObj.AddItem ("DELEGADO REGIONAL DE POLÍCIA")
    LstObj.AddItem ("DEMOLIDOR DE PRÉDIOS")
    LstObj.AddItem ("DEMONSTRADOR DE MERCADORIAS")
    LstObj.AddItem ("DENTISTA DE APARELHO-CIRURGIÃO DENTISTA-ORTOPEDISTA E ORTODONTISTA")
    LstObj.AddItem ("DENTISTA DE TERCEIRA IDADE")
    LstObj.AddItem ("DEPUTADO ESTADUAL E DISTRITAL")
    LstObj.AddItem ("DEPUTADO FEDERAL")
    LstObj.AddItem ("DESENHISTA COPISTA(CAD)")
    LstObj.AddItem ("DESENHISTA INDUSTRIAL (DESIGNER)-DESENHISTA DE PRODUTO GRÁFICO (EMBALAGEM)")
    LstObj.AddItem ("DESENHISTA PROJ")
    LstObj.AddItem ("DESENHISTA PROJETISTA DE MÁQUINAS")
    LstObj.AddItem ("DESENHISTA TÉCNICO (ARQUITETURA)-CADISTA (DESENHISTA TÉCNICO DE ARQUITETURA)")
    LstObj.AddItem ("DESENHISTA TÉCNICO (ILUSTRAÇÕES ARTÍSTICAS)-DESENHISTA DE DESENHO ANIMADO")
    LstObj.AddItem ("DESENHISTA TÉCNICO (ILUSTRAÇÕES TÉCNICAS)")
    LstObj.AddItem ("DESENHISTA TÉCNICO (MOBILIÁRIO)-DESENHISTA DE MÓVEIS")
    LstObj.AddItem ("DESENHISTA TÉCNICO AUXILIAR-DESENHISTA TÉCNICO")
    LstObj.AddItem ("DESENHISTA TÉCNICO DE AERONAVES-DESENHISTA TÉCNICO AERONÁUTICO")
    LstObj.AddItem ("DESENHISTA TÉCNICO DE ARTE-FINAL")
    LstObj.AddItem ("DESENHISTA TÉCNICO DE EMBALAGENS, MAQUETES E LEIAUTES")
    LstObj.AddItem ("DESENHISTA TÉCNICO DE ENGENHARIA CIVIL")
    LstObj.AddItem ("DESENHISTA TÉCNICO DE HIDRÁULICA")
    LstObj.AddItem ("DESENHISTA TÉCNICO DE TOPOGRAFIA")
    LstObj.AddItem ("DESENHISTA TÉCNICO EM ELETRÔNICA")
    LstObj.AddItem ("DESENHISTA TÉCNICO EM VENTILAÇÃO")
    LstObj.AddItem ("DESENHISTA TÉCNICO MECÂNICO-DESENHISTA DE CARROCERIAS")
    LstObj.AddItem ("DESENHISTA TÉCNICO NAVAL")
    LstObj.AddItem ("DESENHISTA TÊXTIL")
    LstObj.AddItem ("DESIDRATADOR DE ALIMENTOS")
    LstObj.AddItem ("DESIGNER DE INTERIORES")
    LstObj.AddItem ("DESINCRUSTADOR DE POÇOS DE PETRÓLEO E GÁS-DESINCRUSTADOR (POÇOS DE PETRÓLEO)")
    LstObj.AddItem ("DESLOCADOR-CONTORCIONISTA")
    LstObj.AddItem ("DESPACHANTE ALFANDEGÁRIO-DESPACHANTE ADUANEIRO")
    LstObj.AddItem ("DESPACHANTE DE BAGAGENS EM AEROPORTOS")
    LstObj.AddItem ("DESPACHANTE OPERACIONAL DE VÔO")
    LstObj.AddItem ("DESRATIZADOR")
    LstObj.AddItem ("DESTILADOR-OPERADOR DE ALAMBIQUE DE FUNCIONAMENTO CONTÍNUO")
    LstObj.AddItem ("DESTILADOR DE LICORES")
    LstObj.AddItem ("DESTILADOR DE MADEIRA-ALCATROEIRO")
    LstObj.AddItem ("DESTILADOR DE ÁLCOOL-OPERADOR DE EQUIPAMENTO DE DESTILAÇÃO DE ÁLCOOL")
    LstObj.AddItem ("DETALHISTA EM DESENHO TÉCNICO")
    LstObj.AddItem ("DIETISTA-AUXILIAR DE DIETISTA")
    LstObj.AddItem ("DIGITADOR DE TERMINAL-DIGITADOR")
    LstObj.AddItem ("DIRETOR ADMINISTRATIVO-SUPERINTENDENTE ADMINISTRATIVO")
    LstObj.AddItem ("DIRETOR ADMINISTRATIVO E FINANCEIRO-SUPERINTENDENTE ADMIN E FINANCEIRO")
    LstObj.AddItem ("DIRETOR DE ARTE")
    LstObj.AddItem ("DIRETOR DE COMPLIANCE")
    LstObj.AddItem ("DIRETOR DE CRÉDITO (EXCETO CRÉDITO IMOBILIÁRIO)")
    LstObj.AddItem ("DIRETOR DE CRÉDITO IMOBILIÁRIO")
    LstObj.AddItem ("DIRETOR DE CRÉDITO RURAL")
    LstObj.AddItem ("DIRETOR DE CÂMBIO E COMÉRCIO EXTERIOR")
    LstObj.AddItem ("DIRETOR DE ESTÚDIO CINEMATOGRÁFICO")
    LstObj.AddItem ("DIRETOR DE FOTOGRAFIA")
    LstObj.AddItem ("DIRETOR DE LEASING")
    LstObj.AddItem ("DIRETOR DE MERCADO DE CAPITAIS")
    LstObj.AddItem ("DIRETOR DE OPERAÇÕES COMERCIAIS (COMÉRCIO ATACADISTA E VAREJISTA)")
    LstObj.AddItem ("DIRETOR DE OPERAÇÕES DE CORREIOS-COORDENADOR GERAL DE OPERAÇÕES DE CORREIOS")
    LstObj.AddItem ("DIRETOR DE OPERAÇÕES DE SERVIÇOS DE TRANSPORTE")
    LstObj.AddItem ("DIRETOR DE PLANEJAMENTO ESTRATÉGICO")
    LstObj.AddItem ("DIRETOR DE PRODUTOS BANCÁRIOS")
    LstObj.AddItem ("DIRETOR DE PRODUÇÃO E OPERAÇÕES DE ALIMENTAÇÃO")
    LstObj.AddItem ("DIRETOR DE PRODUÇÃO E OPERAÇÕES DE HOTEL")
    LstObj.AddItem ("DIRETOR DE PRODUÇÃO E OPERAÇÕES DE TURISMO")
    LstObj.AddItem ("DIRETOR DE PRODUÇÃO E OPERAÇÕES EM EMPRESA AQÜÍCOLA")
    LstObj.AddItem ("DIRETOR DE PRODUÇÃO EM EMPRESA FLORESTAL-DIRETOR DE PRODUÇÃO E OPERAÇÕES")
    LstObj.AddItem ("DIRETOR DE PRODUÇÃO EM EMPRESA PESQUEIRA-DIRETOR DE PRODUÇÃO E OPERAÇÕES")
    LstObj.AddItem ("DIRETOR DE PRODUÇÃO NA AGROPECUÁRIA-DIRETOR DE PRODUÇÃO E OPERAÇÕES")
    LstObj.AddItem ("DIRETOR DE PROGRAMAS DE RÁDIO")
    LstObj.AddItem ("DIRETOR DE PROGRAMAS DE TELEVISÃO-ASSISTENTE DE DIREÇÃO DE TEATRO")
    LstObj.AddItem ("DIRETOR DE RECUPERAÇÃO DE CRÉDITOS EM OPERAÇÕES DE INTERMEDIAÇÃO FINANCEIRA")
    LstObj.AddItem ("DIRETOR DE RECURSOS HUMANOS-DIRETOR DE CAPITAL HUMANO")
    LstObj.AddItem ("DIRETOR DE REDAÇÃO-DIRETOR ADJUNTO")
    LstObj.AddItem ("DIRETOR DE RELAÇÕES INDUSTRIAIS")
    LstObj.AddItem ("DIRETOR DE RISCOS DE MERCADO")
    LstObj.AddItem ("DIRETOR DE SERVIÇOS SOCIAIS-DIRETOR DE DEPARTAMENTO DE ESPORTES")
    LstObj.AddItem ("DIRETOR DE SUPRIMENTOS-DIRETOR DE COMPRAS")
    LstObj.AddItem ("DIRETOR DE SUPRIMENTOS NO SERVIÇO PÚBLICO")
    LstObj.AddItem ("DIRETOR DE TECNOLOGIA DA INFORMAÇÃO")
    LstObj.AddItem ("DIRETOR GERAL DE EMPRESA E ORGANIZAÇÕES (EXCETO DE INTERESSE PÚBLICO)")
    LstObj.AddItem ("DIRETOR REGIONAL EM OPERAÇÕES DE INTERMEDIAÇÃO FINANCEIRA")
    LstObj.AddItem ("DIRETOR REGIONAL(TELECOMUNICAÇÕES)")
    LstObj.AddItem ("DIRETOR TÉCNICO DE UNIDADE HOSPITALAR")
    LstObj.AddItem ("DIRIGENTE E ADMINISTRADOR DE ORGANIZAÇÃO DA SOCIEDADE CIVIL SEM FINS LUCRATIVOS")
    LstObj.AddItem ("DIRIGENTES DE ENTIDADES DE TRABALHADORES-DIRETOR DE SINDICATO DE TRAB")
    LstObj.AddItem ("DIRIGENTES DE ENTIDADES PATRONAIS-DIRETOR DE SINDICATO PATRONAL")
    LstObj.AddItem ("DOQUEIRO-OPERADOR DE DOCAGEM")
    LstObj.AddItem ("DRAMATURGISTA")
    LstObj.AddItem ("DRAMATURGO DE DANÇA")
    LstObj.AddItem ("ECONOMISTA AGROINDUSTRIAL-ANALISTA AGROINDUSTRIAL (ECONOMISTA)")
    LstObj.AddItem ("ECONOMISTA AMBIENTAL-ANALISTA DE ECODESENVOLVIMENTO (ECONOMISTA)")
    LstObj.AddItem ("ECONOMISTA DO SETOR PÚBLICO-ANALISTA DE CONTROLE E GESTÃO (ECONOMISTA)")
    LstObj.AddItem ("ECONOMISTA DOMÉSTICO")
    LstObj.AddItem ("ECONOMISTA FINANCEIRO-ANALISTA DE CONTROLE ORÇAMENTÁRIO (ECONOMISTA)")
    LstObj.AddItem ("ECONOMISTA INDUSTRIAL-ANALISTA DE CADEIAS PRODUTIVAS (ECONOMISTA)")
    LstObj.AddItem ("ECONOMISTA URBANO")
    LstObj.AddItem ("EDITOR DE JORNAL")
    LstObj.AddItem ("EDITOR DE LIVRO")
    LstObj.AddItem ("EDITOR DE MÍDIA ELETRÔNICA")
    LstObj.AddItem ("EDITOR DE REVISTA")
    LstObj.AddItem ("EDITOR DE REVISTA CIENTÍFICA")
    LstObj.AddItem ("EDITOR DE TV E VÍDEO-OPERADOR DE VÍDEO")
    LstObj.AddItem ("EDITOR EXECUTIVO")
    LstObj.AddItem ("ELETRICISTA DE BORDO")
    LstObj.AddItem ("ELETRICISTA DE INSTALAÇÕES (EMBARCAÇÕES)-ELETRICISTA DE EMBARCAÇÕES")
    LstObj.AddItem ("ELETRICISTA DE MANUTENÇÃO DE LINHAS TELEFÔNICAS")
    LstObj.AddItem ("ELETRICISTA DE MANUTENÇÃO INDUSTRIAL")
    LstObj.AddItem ("ELETRICISTA DE TEATRO E TELEVISÃO-ELETRICISTA DE INSTALAÇÕES (CENÁRIOS)")
    LstObj.AddItem ("ELETROMECÂNICO DE MANUTENÇÃO DE ELEVADORES")
    LstObj.AddItem ("ELETROMECÂNICO DE MANUTENÇÃO DE ESCADAS ROLANTES")
    LstObj.AddItem ("ELETROMECÂNICO DE MANUTENÇÃO DE PORTAS AUTOMÁTICAS")
    LstObj.AddItem ("EMBALSAMADOR")
    LstObj.AddItem ("EMENDADOR DE FIOS (ELÉTRICOS E TELEFÔNICOS)")
    LstObj.AddItem ("EMISSOR DE PASSAGENS NO TRANSPORTE RODOVIÁRIO")
    LstObj.AddItem ("EMPALHADOR DE CADEIRAS")
    LstObj.AddItem ("EMPLACADOR")
    LstObj.AddItem ("EMPREGADO DOMÉSTICO ARRUMADOR-ARRUMADOR NO SERVIÇO DOMÉSTICO")
    LstObj.AddItem ("EMPREGADO DOMÉSTICO DIARISTA-EMPREGADO DOMÉSTICO DIARISTA")
    LstObj.AddItem ("EMPREGADO DOMÉSTICO NOS SERVIÇOS GERAIS-CASEIRO")
    LstObj.AddItem ("EMPRESÁRIO DE ESPETÁCULO")
    LstObj.AddItem ("ENC.SERVIÇOS")
    LstObj.AddItem ("ENCARREGADO DE ELEVADOR")
    LstObj.AddItem ("ENCARREGADO DE EQUIPE DE CONSERVAÇÃO DE VIAS PERMANENTES (EXCETO TRILHOS)")
    LstObj.AddItem ("ENCARREGADO DE MANUTENÇÃO DE INSTRUMENTOS DE CONTROLE, MEDIÇÃO E SIMILARES")
    LstObj.AddItem ("ENCARREGADO DE MECERIZAÇÃO")
    LstObj.AddItem ("ENCARREGADO DE SEÇÃO DE CONTROLE DE PRODUÇÃO")
    LstObj.AddItem ("ENCARREGADO DE TRANSPORTE COLETIVO (EXCETO TREM)")
    LstObj.AddItem ("ENCARREGADO GERAL DE FIAÇÃO-CONTRAMESTRE DE FIAÇÃO (INDÚSTRIA TÊXTIL)")
    LstObj.AddItem ("ENCARREGADO GERAL DE MALHARIA-CONTRAMESTRE DE MALHARIA (INDÚSTRIA TÊXTIL)")
    LstObj.AddItem ("ENCARREGADO GERAL DE OPERAÇÕES DE CONSERVAÇÃO DE VIAS PERMANENTES")
    LstObj.AddItem ("ENCARREGADO GERAL DE TECELAGEM")
    LstObj.AddItem ("ENFERMEIRO")
    LstObj.AddItem ("ENFERMEIRO AUDITOR")
    LstObj.AddItem ("ENFERMEIRO DE BORDO")
    LstObj.AddItem ("ENFERMEIRO DO TRABALHO")
    LstObj.AddItem ("ENFERMEIRO INTENSIVISTA-ENFERMEIRO DE TERAPIA INTENSIVA")
    LstObj.AddItem ("ENFERMEIRO NEFROLOGISTA")
    LstObj.AddItem ("ENFERMEIRO NEONATOLOGISTA-ENFERMEIRO DE BERÇÁRIO")
    LstObj.AddItem ("ENFERMEIRO OBSTÉTRICO-ENFERMEIRA PARTEIRA")
    LstObj.AddItem ("ENFERMEIRO PSIQUIÁTRICO")
    LstObj.AddItem ("ENFERMEIRO PUERICULTOR E PEDIÁTRICO")
    LstObj.AddItem ("ENFERMEIRO SANITARISTA-ENFERMEIRO DE SAÚDE PUBLICA")
    LstObj.AddItem ("ENFERMEIRO VETERINÁRIO-AUXILIAR DE ENFERMAGEM VETERINÁRIA")
    LstObj.AddItem ("ENFESTADOR DE ROUPAS-OPERADOR DE MÁQUINA DE ENFESTAR")
    LstObj.AddItem ("ENGARRAFADOR")
    LstObj.AddItem ("ENGASTADOR (JÓIAS)-CRAVADOR DE JÓIAS")
    LstObj.AddItem ("ENGENHEIRO AERONÁUTICO")
    LstObj.AddItem ("ENGENHEIRO AGRIMENSOR-AGRIMENSOR")
    LstObj.AddItem ("ENGENHEIRO CIVIL (ESTRUTURAS METÁLICAS)")
    LstObj.AddItem ("ENGENHEIRO CIVIL (FERROVIAS E METROVIAS)")
    LstObj.AddItem ("ENGENHEIRO CIVIL (MECÂNICA DE SOLOS)")
    LstObj.AddItem ("ENGENHEIRO CIVIL (PONTES E VIADUTOS)")
    LstObj.AddItem ("ENGENHEIRO CIVIL (PORTOS E VIAS NAVEGÁVEIS)")
    LstObj.AddItem ("ENGENHEIRO CIVIL(AEROPORTOS)")
    LstObj.AddItem ("ENGENHEIRO CIVIL(EDIFICAÇÕES)")
    LstObj.AddItem ("ENGENHEIRO CIVIL(HIDROLOGIA)")
    LstObj.AddItem ("ENGENHEIRO CIVIL(HIDRÁULICA)")
    LstObj.AddItem ("ENGENHEIRO CIVIL(TÚNEIS)")
    LstObj.AddItem ("ENGENHEIRO DE GEODÉSIA E TOPOGRAFIA")
    LstObj.AddItem ("ENGENHEIRO DE INSTRUMENTAÇÃO")
    LstObj.AddItem ("ENGENHEIRO DE MANUTENÇÃO DE TELECOMUNICAÇÕES")
    LstObj.AddItem ("ENGENHEIRO DE MATERIAIS (POLÍMEROS)")
    LstObj.AddItem ("ENGENHEIRO DE MINAS (BENEFICIAMENTO)")
    LstObj.AddItem ("ENGENHEIRO DE MINAS (LAVRA A CÉU ABERTO)")
    LstObj.AddItem ("ENGENHEIRO DE MINAS (LAVRA SUBTERRÂNEA)")
    LstObj.AddItem ("ENGENHEIRO DE MINAS (PESQUISA MINERAL)")
    LstObj.AddItem ("ENGENHEIRO DE MINAS (PLANEJAMENTO)")
    LstObj.AddItem ("ENGENHEIRO DE MINAS (PROCESSO)")
    LstObj.AddItem ("ENGENHEIRO DE MINAS (PROJETO)")
    LstObj.AddItem ("ENGENHEIRO DE PRODUÇÃO-ENGENHEIRO DE ORGANIZAÇÃO E MÉTODOS")
    LstObj.AddItem ("ENGENHEIRO DE RISCOS")
    LstObj.AddItem ("ENGENHEIRO DE SEGURANÇA INDUSTRIAL-ENGENHEIRO DE SEGURANÇA DO TRABALHO")
    LstObj.AddItem ("ENGENHEIRO DE SISTEMAS COMPUTACIONAIS-EQUIPAMENTOS")
    LstObj.AddItem ("ENGENHEIRO DE SISTEMAS DE COMUNICAÇÃO-ENGENHEIRO DE REDES DE COMUNICAÇÃO")
    LstObj.AddItem ("ENGENHEIRO DE SOFTWARES COMPUTACIONAIS")
    LstObj.AddItem ("ENGENHEIRO DE TEMPOS E MOVIMENTOS-ENGENHEIRO DE ANÁLISE DE TRABALHO")
    LstObj.AddItem ("ENGENHEIRO DE TRANSMISSÃO")
    LstObj.AddItem ("ENGENHEIRO DE TRANSPORTES")
    LstObj.AddItem ("ENGENHEIRO ELETRICISTA DE MANUTENÇÃO-ENGENHEIRO DE MANUTENÇÃO ELÉTRICA")
    LstObj.AddItem ("ENGENHEIRO ELETROTÉCNICO")
    LstObj.AddItem ("ENGENHEIRO ELETROTÉCNICO DE PROJETOS")
    LstObj.AddItem ("ENGENHEIRO ELETRÔNICO")
    LstObj.AddItem ("ENGENHEIRO ELETRÔNICO DE MANUTENÇÃO-ENGENHEIRO DE MANUTENÇÃO ELETRÔNICA")
    LstObj.AddItem ("ENGENHEIRO ELETRÔNICO DE PROJETOS-ENGENHEIRO DE PROJETOS ELETRÔNICOS")
    LstObj.AddItem ("ENGENHEIRO ESPECIALISTA EM TECNOLOGIA DE PESCADO")
    LstObj.AddItem ("ENGENHEIRO HORTICULTOR")
    LstObj.AddItem ("ENGENHEIRO MECATRÔNICO")
    LstObj.AddItem ("ENGENHEIRO MECÂNICO")
    LstObj.AddItem ("ENGENHEIRO MECÂNICO AUTOMOTIVO-ENGENHEIRO DE MANUTENÇÃO DE VEÍCULOS")
    LstObj.AddItem ("ENGENHEIRO MECÂNICO INDUSTRIAL")
    LstObj.AddItem ("ENGENHEIRO MECÂNICO NUCLEAR-ENGENHEIRO MECÂNICO (ENERGIA NUCLEAR)")
    LstObj.AddItem ("ENGENHEIRO NAVAL-ENGENHEIRO DE CONSTRUÇÃO NAVAL")
    LstObj.AddItem ("ENGENHEIRO PROJETISTA")
    LstObj.AddItem ("ENGENHEIRO PROJETISTA DE TELECOMUNICAÇÕES")
    LstObj.AddItem ("ENGENHEIRO QUÍMICO(PAPEL)")
    LstObj.AddItem ("ENGENHEIRO QUÍMICO(PLÁSTICO)")
    LstObj.AddItem ("ENGENHEIRO QUÍMICO(SIDERURGIA)")
    LstObj.AddItem ("ENGENHEIRO QUÍMICO(TÊXTIL)")
    LstObj.AddItem ("ENGENHEIRO QUÍMICO(UTILIDADES)")
    LstObj.AddItem ("ENGENHEIRO QUÍMICO, EM GERAL")
    LstObj.AddItem ("ENGENHEIRO RODOVIÁRIO")
    LstObj.AddItem ("ENGENHEIRO SANITARISTA")
    LstObj.AddItem ("ENGENHEIROS DE SISTEMAS OPERACIONAIS EM COMPUTAÇÃO")
    LstObj.AddItem ("ENROLADOR DE CHARUTOS")
    LstObj.AddItem ("ENSAIADOR DE DANÇA")
    LstObj.AddItem ("ENTREGADOR DE GÁS (AJUDANTE DE CAMINHÃO)")
    LstObj.AddItem ("ENTREVISTADOR DE PESQUISA EM PROFUNDIDADE")
    LstObj.AddItem ("ENTREVISTADOR DE PESQUISAS DE MERCADO")
    LstObj.AddItem ("ENXUGADOR DE COUROS")
    LstObj.AddItem ("ENXUGADOR DE COUROS E PELES")
    LstObj.AddItem ("EPIDEMIOLOGISTA-CIRURGIÃO DENTISTA")
    LstObj.AddItem ("ESCARFADOR")
    LstObj.AddItem ("ESCAVADEIRISTA")
    LstObj.AddItem ("ESCOLHEDOR DE PAPEL")
    LstObj.AddItem ("ESCRITURÁRIO")
    LstObj.AddItem ("ESCRITURÁRIO DE BANCO")
    LstObj.AddItem ("ESCRIVÃO DE POLÍCIA")
    LstObj.AddItem ("ESCULTOR DE MADEIRA-ENTALHADOR DE MADEIRA")
    LstObj.AddItem ("ESPECIALISTA EM CERÂMICA")
    LstObj.AddItem ("ESPECIALISTA EM INSTRUMENTAÇÃO METROLÓGICA")
    LstObj.AddItem ("ESPECIALISTA EM MATERIAIS DE REFERÊNCIA METROLÓGICA")
    LstObj.AddItem ("ESPECIALISTA EM PESQUISA OPERACIONAL-ANALISTA DE PESQUISA OPERACIONAL")
    LstObj.AddItem ("ESTAMPADOR DE TECIDO")
    LstObj.AddItem ("ESTATÍSTICO (ESTATÍSTICA APLICADA)-BIOESTATÍSTICO")
    LstObj.AddItem ("ESTATÍSTICO-ANALISTA")
    LstObj.AddItem ("ESTATÍSTICO TEÓRICO")
    LstObj.AddItem ("ESTEIREIRO-CONFECCIONADOR DE ESTEIRAS")
    LstObj.AddItem ("ESTENOTIPISTA TÉCNICO PARLAMENTAR")
    LstObj.AddItem ("ESTERILIZADOR DE ALIMENTOS-AJUDANTE DE ESTERILIZAÇÃO (INDÚSTRIA ALIMENTÍCIA)")
    LstObj.AddItem ("ESTETICISTA DE ANIMAIS DOMÉSTICOS")
    LstObj.AddItem ("ESTIRADOR DE COUROS E PELES (ACABAMENTO)")
    LstObj.AddItem ("ESTIRADOR DE COUROS E PELES (PREPARAÇÃO)")
    LstObj.AddItem ("ESTIRADOR DE TUBOS DE METAL SEM COSTURA-ESTIRADOR DE TUBO DE METAL")
    LstObj.AddItem ("ESTOMATOLOGISTA-CIRURGIÃO DENTISTA")
    LstObj.AddItem ("EXAMINADOR DE CABOS, LINHAS ELÉTRICAS E TELEFÔNICAS")
    LstObj.AddItem ("FARMACOTÉCNICO")
    LstObj.AddItem ("FARMACÊUTICO TOXICOLOGISTA")
    LstObj.AddItem ("FATEIRO EM MATADOURO")
    LstObj.AddItem ("FAXINEIRO-AUXILIAR DE LIMPEZA")
    LstObj.AddItem ("FAXINEIRO NO SERVIÇO DOMÉSTICO-EMPREGADO DOMÉSTICO FAXINEIRO")
    LstObj.AddItem ("FAZENDEIRO DE BÚFALOS-CORTE")
    LstObj.AddItem ("FAZENDEIRO DE BÚFALOS-LEITE")
    LstObj.AddItem ("FEIRANTE-AUXILIAR DE FEIRANTE")
    LstObj.AddItem ("FERRAMENTEIRO DE MANDRIS, CALIBRADORES E OUTROS DISPOSITIVOS")
    LstObj.AddItem ("FERREIRO ARMADOR NA CONSTRUÇÃO CIVIL")
    LstObj.AddItem ("FILTRADOR DE GOMA")
    LstObj.AddItem ("FILÓLOGO DICIONARISTA")
    LstObj.AddItem ("FILÓSOFO")
    LstObj.AddItem ("FINALIZADOR DE FILMES")
    LstObj.AddItem ("FISCAL DE AVIAÇÃO CIVIL (FAC)")
    LstObj.AddItem ("FISCAL DE PÁTIO DE USINA DE CONCRETO")
    LstObj.AddItem ("FISCAL DE TRIBUTOS ESTADUAL")
    LstObj.AddItem ("FISCAL DE TRIBUTOS MUNICIPAL")
    LstObj.AddItem ("FISCAL RODOVIÁRIO")
    LstObj.AddItem ("FISCAL TÊXTIL-AGENTE FISCAL TÊXTIL")
    LstObj.AddItem ("FISIOLOGISTA (EXCETO MÉDICO)-PESQUISADOR EM BIOLOGIA HUMANA")
    LstObj.AddItem ("FISIOTERAPEUTA ACUPUNTURISTA")
    LstObj.AddItem ("FITOTECÁRIO")
    LstObj.AddItem ("FLEBOTOMISTA-AUXILIAR DE BANCO DE SANGUE")
    LstObj.AddItem ("FONOAUDIÓLOGO")
    LstObj.AddItem ("FORJADOR PRENSISTA-OPERADOR DE PRENSA (FERRAMENTARIA)")
    LstObj.AddItem ("FORNEIRO DE CUBILÔ-FORNEIRO AUXILIAR DE CUBILÔ")
    LstObj.AddItem ("FORNEIRO DE FORNO-POÇO-OPERADOR DE FORNO-POÇO")
    LstObj.AddItem ("FORNEIRO DE MATERIAL DE CONSTRUÇÃO (TELHAS E TIJOLOS)")
    LstObj.AddItem ("FORNEIRO DE PADARIA")
    LstObj.AddItem ("FORNEIRO DE REAQUECIMENTO E TRATAMENTO TÉRMICO NA METALURGIA")
    LstObj.AddItem ("FORNEIRO DE TRATAMENTO TÉRMICO DE METAIS")
    LstObj.AddItem ("FORNEIRO E OPERADOR (ALTO-FORNO)-AJUDANTE DE FORNEIRO")
    LstObj.AddItem ("FORNEIRO E OPERADOR (CONVERSOR A OXIGÊNIO)")
    LstObj.AddItem ("FORNEIRO E OPERADOR (FORNO ELÉTRICO)-OPERADOR DE FORNO DE INDUÇÃO ELÉTRICA")
    LstObj.AddItem ("FORNEIRO E OPERADOR DE FORNO DE REDUÇÃO DIRETA")
    LstObj.AddItem ("FORNEIRO METALÚRGICO")
    LstObj.AddItem ("FORNEIRO NO RECOZIMENTO DE VIDRO-OPERADOR DE FORNO DE RECOZIMENTO (VIDRO)")
    LstObj.AddItem ("FOSFATIZADOR-OPERADOR DE SUPERFOSFATO")
    LstObj.AddItem ("FOTÓGRAFO INDUSTRIAL")
    LstObj.AddItem ("FOTÓGRAFO PUBLICITÁRIO")
    LstObj.AddItem ("FRALDEIRO-ABS")
    LstObj.AddItem ("FRENTISTA-ATENDENTE DE POSTO DE GASOLINA")
    LstObj.AddItem ("FRESADOR CNC-OPERADOR DE FRESADORA COM COMANDO NUMÉRICO")
    LstObj.AddItem ("FULONEIRO")
    LstObj.AddItem ("FULONEIRO NO ACABAMENTO DE COUROS E PELES")
    LstObj.AddItem ("FUNDIDOR (DEPURAÇÃO E REFINAÇÃO DE METAIS NÃO-FERROSOS)")
    LstObj.AddItem ("FUNDIDOR (JOALHERIA E OURIVESARIA)")
    LstObj.AddItem ("FUNDIDOR A PRESSÃO, FUNDIDOR DE MÁQUINA DE PRESSÃO")
    LstObj.AddItem ("FUNDIDOR MOLDADOR DE METAIS")
    LstObj.AddItem ("FÍSICO")
    LstObj.AddItem ("FÍSICO (ACÚSTICA)")
    LstObj.AddItem ("FÍSICO (ATÔMICA E MOLECULAR)")
    LstObj.AddItem ("FÍSICO (COSMOLOGIA)-COSMOLÓGO")
    LstObj.AddItem ("FÍSICO (ESTATÍSTICA E MATEMÁTICA)")
    LstObj.AddItem ("FÍSICO (FLUIDOS)")
    LstObj.AddItem ("FÍSICO (INSTRUMENTAÇÃO)")
    LstObj.AddItem ("FÍSICO (MATERIAIS)")
    LstObj.AddItem ("FÍSICO (MATÉRIA CONDENSADA)-FÍSICO (ESTADO SÓLIDO)")
    LstObj.AddItem ("FÍSICO (PARTÍCULAS E CAMPOS)")
    LstObj.AddItem ("FÍSICO (PLASMA)")
    LstObj.AddItem ("FÍSICO (TÉRMICA)")
    LstObj.AddItem ("FÍSICO (ÓPTICA)")
    LstObj.AddItem ("FÍSICO NUCLEAR-FÍSICO (NUCLEAR E REATORES)")
    LstObj.AddItem ("GARÇOM (SERVIÇOS DE VINHOS)-DEGUSTADOR DE VINHO")
    LstObj.AddItem ("GELADOR INDUSTRIAL-BODEGUEIRO (GELADOR INDUSTRIAL)")
    LstObj.AddItem ("GELADOR PROFISSIONAL-BODEGUEIRO (GELADOR PROFISSIONAL)")
    LstObj.AddItem ("GENETICISTA")
    LstObj.AddItem ("GEOFÍSICO")
    LstObj.AddItem ("GEOFÍSICO ESPACIAL")
    LstObj.AddItem ("GEOQUÍMICO")
    LstObj.AddItem ("GERENTE DA ADMINISTRAÇÃO DE AEROPORTOS")
    LstObj.AddItem ("GERENTE DE ADMINISTRAÇÃO DE CARTEIRA DE CRÉDITO IMOBILIÁRIO")
    LstObj.AddItem ("GERENTE DE ADMINISTRAÇÃO DE CARTEIRAS DE CÂMBIO E COMÉRCIO EXTERIOR")
    LstObj.AddItem ("GERENTE DE AGÊNCIA")
    LstObj.AddItem ("GERENTE DE ALMOXARIFADO-ADMINISTRADOR DE MATERIAIS")
    LstObj.AddItem ("GERENTE DE ARTE TEATRAL")
    LstObj.AddItem ("GERENTE DE CAPTAÇÃO (FUNDOS E INVESTIMENTOS INSTITUCIONAIS)")
    LstObj.AddItem ("GERENTE DE CENTRO DE FORMAÇÃO PROFISSIONAL EM ESCOLAS PRIVADAS")
    LstObj.AddItem ("GERENTE DE CLIENTES ESPECIAIS (PRIVATE)")
    LstObj.AddItem ("GERENTE DE CONTAS-PESSOA FÍSICA E JURÍDICA")
    LstObj.AddItem ("GERENTE DE CRÉDITO E COBRANÇA")
    LstObj.AddItem ("GERENTE DE CRÉDITO RURAL")
    LstObj.AddItem ("GERENTE DE EMPRESA AÉREA EM AEROPORTOS")
    LstObj.AddItem ("GERENTE DE GRANDES CONTAS (CORPORATE)")
    LstObj.AddItem ("GERENTE DE INFORMAÇÃO")
    LstObj.AddItem ("GERENTE DE INFRA-ESTRUTURA DE TECNOLOGIA DA INFORMAÇÃO")
    LstObj.AddItem ("GERENTE DE PRODUTOS")
    LstObj.AddItem ("GERENTE DE PRODUTOS BANCÁRIOS")
    LstObj.AddItem ("GERENTE DE PRODUÇÃO DE TECNOLOGIA DA INFORMAÇÃO")
    LstObj.AddItem ("GERENTE DE PRODUÇÃO E OPERAÇÕES AQÜÍCOLAS")
    LstObj.AddItem ("GERENTE DE PRODUÇÃO E OPERAÇÕES DA CONSTRUÇÃO CIVIL E OBRAS PÚBLICAS")
    LstObj.AddItem ("GERENTE DE PRODUÇÃO E OPERAÇÕES PESQUEIRAS")
    LstObj.AddItem ("GERENTE DE PROJETO DE PESQUISA")
    LstObj.AddItem ("GERENTE DE PROJETOS DE TECNOLOGIA DA INFORMAÇÃO")
    LstObj.AddItem ("GERENTE DE RECEBIMENTO E EXPEDIÇÃO DE MATERIAIS")
    LstObj.AddItem ("GERENTE DE RECUPERAÇÃO DE CRÉDITO")
    LstObj.AddItem ("GERENTE DE RELAÇÕES INDUSTRIAIS")
    LstObj.AddItem ("GERENTE DE RELAÇÕES PÚBLICAS")
    LstObj.AddItem ("GERENTE DE SEGURANÇA DE TECNOLOGIA DA INFORMAÇÃO")
    LstObj.AddItem ("GERENTE DE SERVIÇOS DE SAÚDE-ADMINISTRADOR DE AMBULATÓRIO")
    LstObj.AddItem ("GERENTE DE SERVIÇOS EDUCACIONAIS DA ÁREA PÚBLICA")
    LstObj.AddItem ("GERENTE DE SERVIÇOS SOCIAIS-CHEFE DE SERVIÇO DE PESQUISA E ESTATÍSTICA")
    LstObj.AddItem ("GERENTE DE SISTEMAS ADMINISTRATIVOS DE PESSOAL")
    LstObj.AddItem ("GERENTE DE SISTEMAS E MÉTODOS ADMINISTRATIVOS")
    LstObj.AddItem ("GERENTE DE SUPORTE TÉCNICO DE TECNOLOGIA DA INFORMAÇÃO")
    LstObj.AddItem ("GERENTE DE TERMINAL EM OPERAÇÕES DE ARMAZENAMENTO")
    LstObj.AddItem ("GERENTE DEPARTAMENTO DE COMPRAS")
    LstObj.AddItem ("GERENTE FINANCEIRO-GERENTE DE ADMINISTRAÇÃO FINANCEIRA")
    LstObj.AddItem ("GERENTE NACIONAL DE COMPRAS")
    LstObj.AddItem ("GERENTE OPERACIONAL FLORESTAL")
    LstObj.AddItem ("GERENTE OPERACIONAL NA AGROPECUÁRIA")
    LstObj.AddItem ("GERENTE REGIONAL DE VENDAS")
    LstObj.AddItem ("GERENTE TÉCNICO COMERCIAL")
    LstObj.AddItem ("GERENTE TÉCNICO NAS OPERAÇÕES DE CORREIOS E TELECOMUNICAÇÕES")
    LstObj.AddItem ("GESSEIRO PLAQUEIRO")
    LstObj.AddItem ("GESTOR DE DOCUMENTOS")
    LstObj.AddItem ("GESTOR DE MANUTENÇÃO")
    LstObj.AddItem ("GESTOR DE RISCOS")
    LstObj.AddItem ("GESTOR PÚBLICO(ADMINISTRADOR)")
    LstObj.AddItem ("GEÓGRAFO")
    LstObj.AddItem ("GEÓLOGO")
    LstObj.AddItem ("GEÓLOGO DE ENGENHARIA")
    LstObj.AddItem ("GOVERNADOR DE ESTADO")
    LstObj.AddItem ("GOVERNADOR DO DISTRITO FEDERAL")
    LstObj.AddItem ("GOVERNANTA EXECUTIVA")
    LstObj.AddItem ("GRAVADOR DE MATRIZ CALCOGRÁFICA")
    LstObj.AddItem ("GRAVADOR DE MATRIZ PARA ROTOGRAVURA (ELETROMECÂNICO E QUÍMICO)")
    LstObj.AddItem ("GRAVADOR DE MATRIZ SERIGRÁFICA")
    LstObj.AddItem ("GRAVADOR DE RELEVOS EM PEDRA-ORNAMENTADOR")
    LstObj.AddItem ("GRAVADOR DE VIDRO A ESMERIL")
    LstObj.AddItem ("GRAVADOR DE VIDRO A ÁGUA-FORTE-FOSCADOR DE VIDRO A ÁCIDO")
    LstObj.AddItem ("GRAVADOR EM OURIVERSARIA")
    LstObj.AddItem ("GRAVADOR, A MÃO (ENCADERNAÇÃO)-DOURADOR, GRAVADOR DE LOMBADAS DE LIVROS")
    LstObj.AddItem ("GUARDA-CIVIL MUNICIPAL-GUARDA-CIVIL METROPOLITANO")
    LstObj.AddItem ("GUARDADOR DE VEÍCULOS-FLANELINHA")
    LstObj.AddItem ("GUINCHEIRO (CONSTRUÇÃO CIVIL)-AJUDANTE DE GUINCHEIRO")
    LstObj.AddItem ("GUINDASTEIRO")
    LstObj.AddItem ("HIDROGENADOR DE ÓLEOS E GORDURAS-OPERADOR DE HIDROGENAÇÃO")
    LstObj.AddItem ("HIDROGEÓLOGO")
    LstObj.AddItem ("ILUMINADOR (TELEVISÃO)")
    LstObj.AddItem ("IMPLANTODONTISTA-CIRURGIÃO DENTISTA")
    LstObj.AddItem ("IMPREGNADOR DE MADEIRA (PRODUTOS ANTIINFLAMÁVEIS)-IMPREGNADOR DE MADEIRA")
    LstObj.AddItem ("IMPRESSOR DE ROTATIVA-AJUDANTE DE IMPRESSOR DE FORMULÁRIOS CONTÍNUOS")
    LstObj.AddItem ("IMPRESSOR DE RÓTULOS")
    LstObj.AddItem ("IMPRESSOR DE TALHO DOCE")
    LstObj.AddItem ("IMPRESSOR DIGITAL")
    LstObj.AddItem ("IMPRESSOR FLEXOGRÁFICO")
    LstObj.AddItem ("IMPRESSOR LETTERSET")
    LstObj.AddItem ("IMPRESSOR MULTILIGHT, MAQUINISTA DE OFFSET")
    LstObj.AddItem ("IMPRESSOR TAMPOGRÁFICO-IMPRESSOR DE TIPOGRAFIA")
    LstObj.AddItem ("IMPRESSOR TIPOGRÁFICO-CILINDRISTA DE IMPRENSA")
    LstObj.AddItem ("INCUBADOR DE OVOS")
    LstObj.AddItem ("INSEMINADOR DE ANIMAIS-INSEMINADOR")
    LstObj.AddItem ("INSPETOR DE ALUNOS DE ESCOLA PRIVADA")
    LstObj.AddItem ("INSPETOR DE AUDITORIA")
    LstObj.AddItem ("INSPETOR DE AVIAÇÃO CIVIL")
    LstObj.AddItem ("INSPETOR DE BORDO")
    LstObj.AddItem ("INSPETOR DE PRESÍDIO")
    LstObj.AddItem ("INSPETOR DE PRODUÇÃO DE SEGUROS")
    LstObj.AddItem ("INSPETOR DE SANEAMENTO")
    LstObj.AddItem ("INSPETOR DE TERMINAL")
    LstObj.AddItem ("INSPETOR DE VIA PERMANENTE (TRILHOS)")
    LstObj.AddItem ("INSPETOR NAVAL")
    LstObj.AddItem ("INSPETOR TÉCNICO DE QUALIDADE")
    LstObj.AddItem ("INSTALADOR DE ANTENAS DE TELEVISÃO")
    LstObj.AddItem ("INSTALADOR DE CORTINAS E PERSIANAS, PORTAS SANFONADAS E BOXE")
    LstObj.AddItem ("INSTALADOR DE ISOLANTES ACÚSTICOS-OPERADOR DE GUNITE")
    LstObj.AddItem ("INSTALADOR DE MATERIAL ISOLANTE, A MÁQUINA (EDIFICAÇÕES)")
    LstObj.AddItem ("INSTALADOR DE PAINÉIS")
    LstObj.AddItem ("INSTALADOR DE SOM E ACESSÓRIOS DE VEÍCULOS")
    LstObj.AddItem ("INSTALADOR DE TUBULAÇÕES (AERONAVES)")
    LstObj.AddItem ("INSTALADOR DE TUBULAÇÕES (EMBARCAÇÕES)")
    LstObj.AddItem ("INSTALADOR DE TUBULAÇÕES DE GÁS COMBUSTÍVEL (PRODUÇÃO E DISTRIBUIÇÃO)")
    LstObj.AddItem ("INSTALADOR DE TUBULAÇÕES DE VAPOR (PRODUÇÃO E DISTRIBUIÇÃO)")
    LstObj.AddItem ("INSTALADOR ELETRICISTA (TRAÇÃO DE VEÍCULOS)")
    LstObj.AddItem ("INSTALADOR HIDRÁULICO")
    LstObj.AddItem ("INSTALADOR REPARADOR DE EQUIPAMENTO DE FORÇA")
    LstObj.AddItem ("INSTALADOR-REPARADOR DE EQUIPAMENTOS DE ENERGIA EM TELEFONIA")
    LstObj.AddItem ("INSTALADOR-REPARADOR DE EQUIPAMENTOS DE TRANSMISSÃO EM TELEFONIA")
    LstObj.AddItem ("INSTALADOR-REPARADOR DE REDES E CABOS TELEFÔNICOS")
    LstObj.AddItem ("INSTALADORREPARADOR DE LINHAS TELEFÔNICAS AÉREAS E SUBTERRÂNEAS")
    LstObj.AddItem ("INSTRUMENTADOR CIRÚRGICO (ENFERMEIRO)-ENFERMEIRO DE CENTRO CIRÚRGICO")
    LstObj.AddItem ("INSTRUMENTADORA CIRÚRGICA")
    LstObj.AddItem ("INSTRUTOR DE AUTO ESCOLA")
    LstObj.AddItem ("INSTRUTOR DE EQUITAÇÃO PARA EQUOTERAPIA-INSTRUTOR DE CURSOS LIVRES")
    LstObj.AddItem ("INSTRUTOR DE MOTORISTAS")
    LstObj.AddItem ("INSTRUTOR DE TREINAMENTO AGROPECUÁRIO")
    LstObj.AddItem ("INTRUTOR DE PILOTAGEM DE HELICÓPTEROS")
    LstObj.AddItem ("INVESTIGADOR DE POLÍCIA-AGENTE POLICIAL")
    LstObj.AddItem ("INVESTIGADOR PARTICULAR")
    LstObj.AddItem ("ISOLADOR TÉRMICO")
    LstObj.AddItem ("JATEADOR DE VIDRO")
    LstObj.AddItem ("JOALHEIRO OURIVES NA FABRICAÇÃO E REPARAÇÃO")
    LstObj.AddItem ("JUIZ AUDITOR FEDERAL-JUSTIÇA MILITAR")
    LstObj.AddItem ("JUIZ AUXILIAR(KARETÊ)")
    LstObj.AddItem ("JUIZ DE DIREITO DE PRIMEIRA INSTÂNCIA")
    LstObj.AddItem ("JUIZ DE LINHA (VÔLEI)")
    LstObj.AddItem ("JUIZ DO TRABALHO")
    LstObj.AddItem ("JUIZ DOS TRIBUNAIS MILITARES ESTADUAIS")
    LstObj.AddItem ("JUIZ FEDERAL-JUIZ DO TRIBUNAL REGIONAL FEDERAL")
    LstObj.AddItem ("JURISTA")
    LstObj.AddItem ("JÓQUEI PROFISSIONAL")
    LstObj.AddItem ("KARDEXISTA-FICHARISTA")
    LstObj.AddItem ("LACEIRO DE CABOS DE AÇO-OPERADOR DE LAÇOS DE CABOS DE AÇO")
    LstObj.AddItem ("LACRADOR DE EMBALAGENS, A MÁQUINA")
    LstObj.AddItem ("LADRILHEIRO-AZULEJADOR")
    LstObj.AddItem ("LAGAREIRO-AJUDANTE DE PRODUÇÃO DE ÓLEOS VEGETAIS-NA INDÚSTRIA ALIMENTAR")
    LstObj.AddItem ("LAMINADOR DE MADEIRA")
    LstObj.AddItem ("LAMINADOR DE METAIS NÃO-FERROSOS")
    LstObj.AddItem ("LAMINADOR DE METAIS PRECIOSOS, A MÁQUINA-BATE-FOLHA A MÁQUINA")
    LstObj.AddItem ("LAMINADOR DE PRATA")
    LstObj.AddItem ("LAMINADOR GRÁFICO")
    LstObj.AddItem ("LAPIDÁRIO DE PEDRAS SEMI-PRECIOSAS")
    LstObj.AddItem ("LAVADEIRO, EM GERAL")
    LstObj.AddItem ("LAVADOR DE GARRAFAS, VIDROS E OUTROS UTENSÍLIOS")
    LstObj.AddItem ("LAVADOR DE PEÇAS")
    LstObj.AddItem ("LAVADOR DE ROUPAS-LAVADOR DE ROUPA A SECO")
    LstObj.AddItem ("LAVADOR DE ROUPAS À MAQUINA INDUSTRIAL")
    LstObj.AddItem ("LAVADOR DE TAPETES")
    LstObj.AddItem ("LEIAUTISTA DE CIRCUITOS IMPRESSOS")
    LstObj.AddItem ("LEITURISTA-ANOTADOR DE CONSUMO DE ENERGIA ELÉTRICA, ÁGUA E GÁS")
    LstObj.AddItem ("LIGADOR DE LINHAS TELEFÔNICAS")
    LstObj.AddItem ("LIMPADOR A SECO, A MÁQUINA")
    LstObj.AddItem ("LIMPADOR DE FACHADAS COM JATO-LIMPADOR DE FACHADAS")
    LstObj.AddItem ("LIMPADOR DE FRUTAS E LEGUMES PARA CONSERVA-COZINHADOR DE FRUTAS E LEGUMES")
    LstObj.AddItem ("LIMPADOR DE ROUPAS A SECO, A MÃO")
    LstObj.AddItem ("LIMPADOR DE VIDROS-LAVADOR DE VIDROS")
    LstObj.AddItem ("LIMPEZA CONSERVAÇÃO")
    LstObj.AddItem ("LINGOTADOR-AJUDANTE DE LINGOTAMENTO")
    LstObj.AddItem ("LINOTIPISTA-COMPOSITOR DE TEXTO")
    LstObj.AddItem ("LIXADOR DE COUROS E PELES")
    LstObj.AddItem ("LIXEIRO")
    LstObj.AddItem ("LOCUTOR-OPERADOR")
    LstObj.AddItem ("LOCUTOR DE RODEIO")
    LstObj.AddItem ("LOCUTOR PUBLICITÁRIO DE RÁDIO E TELEVISÃO-LOCUTOR ANUNCIADOR")
    LstObj.AddItem ("LUBRIFICADOR DE VEÍCULOS AUTOMOTORES (EXCETO EMBARCAÇÕES)")
    LstObj.AddItem ("LUDOMOTRICISTA-CINESIÓLOGO LUDOMOTRICISTA")
    LstObj.AddItem ("LUSTRADOR DE PEÇAS DE MADEIRA-AJUDANTE DE LUSTRADOR")
    LstObj.AddItem ("LUTADOR DE TAEKWONDÔ")
    LstObj.AddItem ("LUTHIER (RESTAURAÇÃO DE CORDAS ARCADAS)")
    LstObj.AddItem ("LÍDER DE COMUNIDADE CAIÇARA")
    LstObj.AddItem ("LÍDER DE FERRAMENTARIA")
    LstObj.AddItem ("LÍDER DE PRODUÇÃO, NO ACABAMENTO DE CHAPAS E METAIS-ENCARREGADO DE ACABAMENTO")
    LstObj.AddItem ("LÍDER PARTIDÁRIO")
    LstObj.AddItem ("LÍDER PRODUTIVO DE MANUTENÇÃO ELETROELETRÔNICA VEICULAR")
    LstObj.AddItem ("MADEIREIRO DE SUBSOLO-NA MINERAÇÃO-ESCORADOR DE MINAS")
    LstObj.AddItem ("MADRINHEIRO")
    LstObj.AddItem ("MAJOR BOMBEIRO MILITAR-MAJOR DO CORPO DE BOMBEIROS MILITAR")
    LstObj.AddItem ("MAJOR DA POLÍCIA MILITAR")
    LstObj.AddItem ("MALABARISTA")
    LstObj.AddItem ("MALTEIRO (GERMINAÇÃO)-OPERADOR DE GERMINAÇÃO")
    LstObj.AddItem ("MANDRILADOR CNC-OPERADOR DE MANDRILADORA COM COMANDO NUMÉRICO")
    LstObj.AddItem ("MANICURO-MANICURE")
    LstObj.AddItem ("MANOBRISTA")
    LstObj.AddItem ("MANTEIGUEIRO NA FABRICAÇÃO DE LATICÍNIO-OPERADOR DE BATEDEIRA")
    LstObj.AddItem ("MANTENEDOR DE SISTEMAS ELETROELETRÔNICOS DE SEGURANÇA")
    LstObj.AddItem ("MAQUETISTA NA MARCENARIA")
    LstObj.AddItem ("MAQUIADOR DE CINEMA, TEATRO E TV")
    LstObj.AddItem ("MAQUILADOR")
    LstObj.AddItem ("MAQUINISTA DE CINEMA E VÍDEO-ASSISTENTE DE ESTÚDIO (CINEMA E VÍDEO)")
    LstObj.AddItem ("MAQUINISTA DE CONICALEIRA-OPERADOR DE CONICALEIRA")
    LstObj.AddItem ("MAQUINISTA DE EMBARCAÇÕES-CHEFE DE MÁQUINA-NO TRANSPORTE MARÍTIMO")
    LstObj.AddItem ("MAQUINISTA DE FILATÓRIO")
    LstObj.AddItem ("MAQUINISTA DE FUNDIÇÃO (CENTRÍFUGA)-OPERADOR DE MÁQUINA CENTRIFUGADORA")
    LstObj.AddItem ("MAQUINISTA DE MANOBRAS")
    LstObj.AddItem ("MAQUINISTA DE MÁQUINA FIXA")
    LstObj.AddItem ("MAQUINISTA DE TREM-MAQUINISTA DE LOCOMOTIVA")
    LstObj.AddItem ("MAQUINISTA DE TREM METROPOLITANO-OPERADOR DE LOCOMOTIVA")
    LstObj.AddItem ("MAQUINISTA DE USINA TERMOELÉTRICA-OPERADOR DE CENTRAL TERMOELÉTRICA")
    LstObj.AddItem ("MAQUINISTA FERROVIÁRIO-OPERADOR DE MÁQUINA RODOFERROVIÁRIA")
    LstObj.AddItem ("MAQUINISTA FOGUISTA")
    LstObj.AddItem ("MARCADOR DE CHAPAS")
    LstObj.AddItem ("MARCADOR DE PRODUTOS (SIDERÚRGICO E METALÚRGICO)")
    LstObj.AddItem ("MARCADOR DE TORAS")
    LstObj.AddItem ("MARCENEIRO NAVAL")
    LstObj.AddItem ("MARCHETEIRO")
    LstObj.AddItem ("MARINHEIRO DE CONVÉS (MARÍTIMO E FLUVIÁRIO)-CONTRAMESTRE FLUVIAL")
    LstObj.AddItem ("MARINHEIRO DE MÁQUINAS")
    LstObj.AddItem ("MARISQUEIRO")
    LstObj.AddItem ("MARQUEIRO-NA MINERAÇÃO")
    LstObj.AddItem ("MARTELEIRO DE CUTELARIA")
    LstObj.AddItem ("MARTELETEIRO-NA CONSTRUÇÃO CIVIL")
    LstObj.AddItem ("MARTELETEIRO DETONADOR")
    LstObj.AddItem ("MASSOTERAPEUTA")
    LstObj.AddItem ("MATEIRO (INVENTÁRIO DE FLORESTAS)")
    LstObj.AddItem ("MATEIRO-GUIA")
    LstObj.AddItem ("MATEMÁTICO")
    LstObj.AddItem ("MATEMÁTICO INDUSTRIAL")
    LstObj.AddItem ("MATIZADOR DE COUROS E PELES")
    LstObj.AddItem ("MAÇAROQUEIRO")
    LstObj.AddItem ("MECÂNICO AFIADOR")
    LstObj.AddItem ("MECÂNICO AJUSTADOR")
    LstObj.AddItem ("MECÂNICO DE INSTRUMENTOS DE PRECISÃO")
    LstObj.AddItem ("MECÂNICO DE MANUTENÇÃO DE APARELHOS ESPORTIVOS E DE GINÁSTICA")
    LstObj.AddItem ("MECÂNICO DE MANUTENÇÃO DE BOMBA INJETORA (EXCETO DE VEÍCULOS AUTOMOTORES)")
    LstObj.AddItem ("MECÂNICO DE MANUTENÇÃO DE COMPRESSORES DE AR")
    LstObj.AddItem ("MECÂNICO DE MANUTENÇÃO DE INSTALAÇÕES MECÂNICAS DE EDIFÍCIOS")
    LstObj.AddItem ("MECÂNICO DE MANUTENÇÃO DE MÁQUINAS OPERATRIZES (LAVRA DE MADEIRA)")
    LstObj.AddItem ("MECÂNICO DE MANUTENÇÃO DE PARQUES DE DIVERSÕES")
    LstObj.AddItem ("MECÂNICO DE MANUTENÇÃO DE TRANSMISSÃO-MECÂNICO DE MANUTENÇÃO DE REDUTORES")
    LstObj.AddItem ("MECÂNICO DE MANUTENÇÃO DE TURBOCOMPRESSORES")
    LstObj.AddItem ("MECÂNICO DE MANUTENÇÃO E ELETRICISTA-OPERADOR ELETROMECÂNICO")
    LstObj.AddItem ("MECÂNICO DE MOTONETAS")
    LstObj.AddItem ("MECÂNICO DE MOTORES AGRÍCOLAS")
    LstObj.AddItem ("MECÂNICO DE PERFURATRIZES")
    LstObj.AddItem ("MECÂNICO DE PONTE-ROLANTE")
    LstObj.AddItem ("MECÂNICO DE RECRAVADEIRA")
    LstObj.AddItem ("MECÂNICO DE ROTATIVA (INDÚSTRIA GRÁFICA)-MECÂNICO DE MANUTENÇÃO DE MÁQUINAS")
    LstObj.AddItem ("MECÂNICO DE USINAGEM (MANUTENÇÃO)")
    LstObj.AddItem ("MECÂNICO DE VÔO")
    LstObj.AddItem ("MECÂNICO DIESEL (EXCETO DE VEÍCULOS AUTOMOTORES)")
    LstObj.AddItem ("MECÂNICO ELETRICISTA DE AUTOMÓVEIS, MECÂNICO ELETRICISTA DE VEÍCULOS")
    LstObj.AddItem ("MECÂNICO ELETRICISTA DE AVIÕES")
    LstObj.AddItem ("MECÂNICO ELETRICISTA DE DIESEL (VEÍCULOS AUTOMOTORES)")
    LstObj.AddItem ("MECÂNICO LUBRIFICADOR INDUSTRIAL")
    LstObj.AddItem ("MECÂNICO LUBRIFICADOR(EMBARCAÇÕES)")
    LstObj.AddItem ("MECÂNICO MONTADOR DE MOTORES DE AERONAVES")
    LstObj.AddItem ("MECÂNICO MONTADOR DE MOTORES DE EMBARCAÇÕES-MECÂNICO DE MOTORES MARÍTIMOS")
    LstObj.AddItem ("MECÂNICO NAVAL")
    LstObj.AddItem ("MECÂNICO REPARADOR DE BOMBAS HIDRÁULICAS")
    LstObj.AddItem ("MECÂNICOS DE TURBINAS A VAPOR E GÁS")
    LstObj.AddItem ("MEIO OFICIAL MECÂNICO DE REFRIGERAÇÃO")
    LstObj.AddItem ("MEMBRO DE LIDERANÇA QUILOMBOLA-COORDENADOR DE ASSOCIAÇÃO QUILOMBOLA")
    LstObj.AddItem ("MEMBRO SUPERIOR DO PODER EXECUTIVO (GOVERNO)")
    LstObj.AddItem ("MEMORIALISTA DE NÃO-FICÇÃO")
    LstObj.AddItem ("MENSAGEIRO (CORREIOS E TELÉGRAFOS)")
    LstObj.AddItem ("MERCERIZADOR DE FIOS E TECIDOS-OPERADOR DE IMPERMEABILIZADOR DE TECIDOS")
    LstObj.AddItem ("MERGULHADOR PROFISSIONAL (RASO E PROFUNDO)-MERGULHADOR")
    LstObj.AddItem ("MESTRE DE ACABAMENTO DE PEÇAS (PLÁSTICO E BORRACHA)")
    LstObj.AddItem ("MESTRE DE AFIAÇÃO (FERRAMENTAS)-MESTRE (AFIADOR DE FERRAMENTAS)")
    LstObj.AddItem ("MESTRE DE FERRAMENTAS")
    LstObj.AddItem ("MESTRE DE FORNO ELÉTRICO-MESTRE DE FORNO DE RESISTÊNCIA")
    LstObj.AddItem ("MESTRE DE PEQUENA CABOTAGEM")
    LstObj.AddItem ("MESTRE DE PRODUÇÃO (INDÚSTRIA DE MÁQUINAS E OUTROS EQUIPAMENTOS MECÂNICOS)")
    LstObj.AddItem ("MESTRE DE SEÇÃO DE CALDEIRARIA PESADA")
    LstObj.AddItem ("MESTRE DE SIDERURGIA")
    LstObj.AddItem ("MESTRE DE SOLDAGEM-ENCARREGADO DE OXICORTE")
    LstObj.AddItem ("MESTRE DE USINAGEM E MONTAGEM")
    LstObj.AddItem ("MESTRE DOCEIRO-CHEFE DE CONFEITARIA")
    LstObj.AddItem ("MESTRE FERREIRO")
    LstObj.AddItem ("MESTRE FLUVIAL")
    LstObj.AddItem ("MESTRE FUNDIDOR A PRESSÃO")
    LstObj.AddItem ("MESTRE GRAVADOR TÊXTIL")
    LstObj.AddItem ("MESTRE MECÂNICO DE EXTRUSÃO DE ALUMÍNIO")
    LstObj.AddItem ("MESTRE SERRALHEIRO DE ESTAMPARIA")
    LstObj.AddItem ("METABOLOGISTA")
    LstObj.AddItem ("METEOROLOGISTA")
    LstObj.AddItem ("METROLOGISTA AUXILIAR")
    LstObj.AddItem ("MICROBIOLOGISTA")
    LstObj.AddItem ("MICROFONISTA")
    LstObj.AddItem ("MINIATURISTA (ARTESÃO DE VIDROS)")
    LstObj.AddItem ("MINISTRO DE ESTADO")
    LstObj.AddItem ("MINISTRO DO SUPERIOR TRIBUNAL DE JUSTIÇA")
    LstObj.AddItem ("MINISTRO DO SUPERIOR TRIBUNAL DO TRABALHO")
    LstObj.AddItem ("MINISTRO DO SUPERIOR TRIBUNAL MILITAR")
    LstObj.AddItem ("MINISTRO DO SUPREMO TRIBUNAL FEDERAL")
    LstObj.AddItem ("MISTURADOR DE CAFÉ")
    LstObj.AddItem ("MISTURADOR DE FIOS DE FIBRAS DE VIDRO")
    LstObj.AddItem ("MODELADOR DE METAIS (FUNDIÇÃO)-MODELADOR DE FERRAMENTARIA")
    LstObj.AddItem ("MODELADOR DE PNEUMÁTICOS")
    LstObj.AddItem ("MODELISTA")
    LstObj.AddItem ("MODELISTA DE CALÇADOS")
    LstObj.AddItem ("MODELISTA DE MADEIRA")
    LstObj.AddItem ("MODELISTA DE ROUPAS-MOLDADOR DE ROUPAS")
    LstObj.AddItem ("MODELISTA EM CERÂMICA")
    LstObj.AddItem ("MODELO DE PASSARELA")
    LstObj.AddItem ("MODELO PUBLICITÁRIO-MODELO COMERCIAL")
    LstObj.AddItem ("MODELO VIVO")
    LstObj.AddItem ("MOEDOR DE CAFÉ")
    LstObj.AddItem ("MOEDOR DE SAL")
    LstObj.AddItem ("MOLDADOR DE CORPOS DE PROVA EM USINAS DE CONCRETO")
    LstObj.AddItem ("MOLDADOR DE LENTES-MOLDADOR (VIDROS)")
    LstObj.AddItem ("MOLDADOR DE PARAFINAS")
    LstObj.AddItem ("MOLDADOR DE PARAFINAS-CONFECCIONADOR DE VELAS POR MOLDAGEM")
    LstObj.AddItem ("MOLDADOR DE PLÁSTICO POR INJEÇÃO-INJETOR DE PLÁSTICO")
    LstObj.AddItem ("MOLDADOR MACHEIRO(MANUAL)")
    LstObj.AddItem ("MOLDADOR, A MÃO-ACABADOR DE MOLDES (FUNDIÇÃO)")
    LstObj.AddItem ("MOLEIRO (TRATAMENTOS QUÍMICOS E AFINS)-OPERADOR DE MOINHO")
    LstObj.AddItem ("MOLEIRO DE CEREAIS (EXCETO ARROZ)-MOENDEIRO (FARINHEIRO)")
    LstObj.AddItem ("MOLEIRO DE ESPECIARIAS-MOEDOR DE CONDIMENTO")
    LstObj.AddItem ("MOLEIRO DE MINÉRIOS-CAIEIRO-NA FABRICAÇÃO DE CAL")
    LstObj.AddItem ("MONITOR DE ALUNOS")
    LstObj.AddItem ("MONOTIPISTA-FUNDIDOR DE TIPOS")
    LstObj.AddItem ("MONTADOR DE ANDAIMES (CENÁRIOS)")
    LstObj.AddItem ("MONTADOR DE ANDAIMES (EDIFICAÇÕES)")
    LstObj.AddItem ("MONTADOR DE ARTE-FINAL")
    LstObj.AddItem ("MONTADOR DE ARTEFATOS DE COURO (EXCETO ROUPAS E CALÇADOS)")
    LstObj.AddItem ("MONTADOR DE BICICLETAS")
    LstObj.AddItem ("MONTADOR DE BOBINAS")
    LstObj.AddItem ("MONTADOR DE BRINQUEDOS DE PANO")
    LstObj.AddItem ("MONTADOR DE CALÇADOS-APONTADOR DE BICOS (CALÇADOS)")
    LstObj.AddItem ("MONTADOR DE CENTRAIS TELEFÔNICAS")
    LstObj.AddItem ("MONTADOR DE EMBALAGENS")
    LstObj.AddItem ("MONTADOR DE EQUIPAMENTOS ELETRÔNICOS (APARELHOS MÉDICOS)")
    LstObj.AddItem ("MONTADOR DE EQUIPAMENTOS ELETRÔNICOS (COMPUTADORES E EQUIPAMENTOS AUXILIARES)")
    LstObj.AddItem ("MONTADOR DE EQUIPAMENTOS ELETRÔNICOS (INSTALAÇÕES DE SINALIZAÇÃO)")
    LstObj.AddItem ("MONTADOR DE EQUIPAMENTOS ELETRÔNICOS (MÁQUINAS INDUSTRIAIS)")
    LstObj.AddItem ("MONTADOR DE EQUIPAMENTOS ELETRÔNICOS (RÁDIO E TV)")
    LstObj.AddItem ("MONTADOR DE EQUIPAMENTOS ELÉTRICOS (APARELHOS ELETRODOMÉSTICOS)")
    LstObj.AddItem ("MONTADOR DE EQUIPAMENTOS ELÉTRICOS (ELEVADORES E EQUIPAMENTOS SIMILARES)")
    LstObj.AddItem ("MONTADOR DE EQUIPAMENTOS ELÉTRICOS (MOTORES E DÍNAMOS)-MONTADOR DE DÍNAMOS")
    LstObj.AddItem ("MONTADOR DE EQUIPAMENTOS ELÉTRICOS-MONTADOR DE APARELHOS ELÉTRICOS")
    LstObj.AddItem ("MONTADOR DE ESQUADRIAS DE MADEIRA-CARPINTEIRO (ESQUADRIAS)")
    LstObj.AddItem ("MONTADOR DE ESTRUTURAS METÁLICAS-COLOCADOR DE ESTRUTURAS METÁLICAS")
    LstObj.AddItem ("MONTADOR DE FILMES DE CINEMA")
    LstObj.AddItem ("MONTADOR DE INSTRUMENTOS DE CORDA")
    LstObj.AddItem ("MONTADOR DE INSTRUMENTOS DE PRECISÃO")
    LstObj.AddItem ("MONTADOR DE INSTRUMENTOS DE ÓPTICA")
    LstObj.AddItem ("MONTADOR DE INSTRUMENTOS ELÉTRICOS DE MEDIÇÃO-MONTADOR DE EQUIPAMENTOS")
    LstObj.AddItem ("MONTADOR DE LINHA DE TRANSMISSÃO E REDE DE DISTRIBUIÇÃO")
    LstObj.AddItem ("MONTADOR DE MOTORES A GASOLINA")
    LstObj.AddItem ("MONTADOR DE MÁQUINAS DE MINAS E PEDREIRAS-MONTADOR DE MÁQUINAS DE EXTRAÇÃO")
    LstObj.AddItem ("MONTADOR DE MÁQUINAS GRÁFICAS")
    LstObj.AddItem ("MONTADOR DE MÁQUINAS OPERATRIZES PARA MADEIRA")
    LstObj.AddItem ("MONTADOR DE MÁQUINAS TÊXTEIS-MONTADOR DE MÁQUINAS DE FIAÇÃO")
    LstObj.AddItem ("MONTADOR DE MÁQUINAS-FERRAMENTAS (USINAGEM DE METAIS)-INSTALADOR DE MÁQUINAS")
    LstObj.AddItem ("MONTADOR DE PALETES")
    LstObj.AddItem ("MONTADOR DE PNEUS")
    LstObj.AddItem ("MONTADOR DE PONTES ROLANTES")
    LstObj.AddItem ("MONTADOR DE SISTEMAS DE COMBUSTÍVEL DE AERONAVES")
    LstObj.AddItem ("MONTADOR DE SISTEMAS ELETROELETRÔNICOS DE SEGURANÇA")
    LstObj.AddItem ("MONTADOR DE TRANSFORMADORES")
    LstObj.AddItem ("MONTADOR DE TURBINAS")
    LstObj.AddItem ("MONTADOR DE VEÍCULOS AUTOMOTORES (LINHA DE MONTAGEM)")
    LstObj.AddItem ("MONTADOR MECÂNICO (MÁQUINAS INDUSTRIAIS)")
    LstObj.AddItem ("MONTADOR MECÂNICO DE MÁQUINAS DE TERRAPLENAGEM-MONTADOR DE MÁQUINAS")
    LstObj.AddItem ("MONTADOR MULTIFUNCIONAL EM MÁQUINAS AGRÍCOLAS")
    LstObj.AddItem ("MONTADOR NAVAL(ESTRUTURAS)")
    LstObj.AddItem ("MONTADOR, A MÃO")
    LstObj.AddItem ("MORDOMO DE HOTELARIA")
    LstObj.AddItem ("MORDOMO DE RESIDÊNCIA-GOVERNANTA DE RESIDÊNCIA")
    LstObj.AddItem ("MOSAÍSTA")
    LstObj.AddItem ("MOTOCICLISTA NO TRANSPORTE DE DOCUMENTOS E PEQUENOS VOLUMES-MOTOBOY")
    LstObj.AddItem ("MOTORISTA DE EMPILHADEIRA-OPERADOR DE EMPILHADEIRA")
    LstObj.AddItem ("MOTORISTA DE TRÓLEBUS")
    LstObj.AddItem ("MOTORISTA DE ÔNIBUS RODOVIÁRIO")
    LstObj.AddItem ("MOTORISTA DE ÔNIBUS URBANO")
    LstObj.AddItem ("MOTORISTA OPERACIONAL DE GUINCHO-MOTORISTA DE CAMINHÃO-GUINCHO LEVE")
    LstObj.AddItem ("MOTORISTA OPERADOR DE BETONEIRA")
    LstObj.AddItem ("MOTORISTA OPERADOR DE BOMBA DE CONCRETO")
    LstObj.AddItem ("MOTORISTA OPERADOR DE CAMINHÃOBETONEIRA")
    LstObj.AddItem ("MOTORISTA SOCORRISTA")
    LstObj.AddItem ("MOTORISTA VIGILANTE")
    LstObj.AddItem ("MOTORNEIRO-OPERADOR DE AUTOMOTRIZ")
    LstObj.AddItem ("MOÇO DE CONVÉS (MARÍTIMO E FLUVIÁRIO)-MARINHEIRO FLUVIAL DE CONVÉS")
    LstObj.AddItem ("MOÇO DE MÁQUINAS (MARÍTIMO E FLUVIÁRIO)-MARINHEIRO FLUVIAL DE MÁQUINAS")
    LstObj.AddItem ("MUSEÓLOGO")
    LstObj.AddItem ("MÃE SUBSTITUTA")
    LstObj.AddItem ("MÉDICO ACUPUNTURISTA")
    LstObj.AddItem ("MÉDICO ANESTESISTA")
    LstObj.AddItem ("MÉDICO ANGIOLOGISTA-ANGIOLOGISTA")
    LstObj.AddItem ("MÉDICO CIRURGIÃO CARDIOVASCULAR-CIRURGIÃO CARDIOVASCULAR")
    LstObj.AddItem ("MÉDICO CIRURGIÃO DE CABEÇA E PESCOÇO-CIRURGIÃO DE CABEÇA E PESCOÇO")
    LstObj.AddItem ("MÉDICO CIRURGIÃO DO APARELHO DIGESTIVO-CIRURGIÃO DO APARELHO DIGESTIVO")
    LstObj.AddItem ("MÉDICO CIRURGIÃO GERAL-CIRURGIÃO")
    LstObj.AddItem ("MÉDICO CIRURGIÃO PEDIÁTRICO-CIRURGIÃO PEDIÁTRICO")
    LstObj.AddItem ("MÉDICO CIRURGIÃO PLÁSTICO-CIRURGIÃO PLÁSTICO")
    LstObj.AddItem ("MÉDICO CIRURGIÃO TORÁCICO-CIRURGIÃO TORÁCICO")
    LstObj.AddItem ("MÉDICO CITOPATOLOGISTA-CITOPATOLOGISTA")
    LstObj.AddItem ("MÉDICO DE SAÚDE DA FAMÍLIA-MÉDICO COMUNITÁRIO")
    LstObj.AddItem ("MÉDICO DERMATOLOGISTA-DERMATOLOGISTA")
    LstObj.AddItem ("MÉDICO DO CORAÇÃO")
    LstObj.AddItem ("MÉDICO DO TRABALHO")
    LstObj.AddItem ("MÉDICO EM ELETROENCEFALOGRAFIA")
    LstObj.AddItem ("MÉDICO EM MEDICINA DE TRÁFEGO-MÉDICO DO TRÁFEGO")
    LstObj.AddItem ("MÉDICO EM MEDICINA INTENSIVA-CETEÍSTA")
    LstObj.AddItem ("MÉDICO ENDOSCOPISTA")
    LstObj.AddItem ("MÉDICO FISIATRA-FISIATRA")
    LstObj.AddItem ("MÉDICO FONIATRA-FONIATRA")
    LstObj.AddItem ("MÉDICO FÍSICO")
    LstObj.AddItem ("MÉDICO GASTROENTEROLOGISTA-GASTROENTEROLOGISTA")
    LstObj.AddItem ("MÉDICO GENETICISTA")
    LstObj.AddItem ("MÉDICO GERIATRA-GERIATRA")
    LstObj.AddItem ("MÉDICO HEMATOLOGISTA-HEMATOLOGISTA")
    LstObj.AddItem ("MÉDICO HEMOTERAPEUTA-HEMOTERAPEUTA")
    LstObj.AddItem ("MÉDICO HOMEOPATA")
    LstObj.AddItem ("MÉDICO IMUNOLOGISTA")
    LstObj.AddItem ("MÉDICO INFECTOLOGISTA-INFECTOLOGISTA")
    LstObj.AddItem ("MÉDICO INTERNISTA")
    LstObj.AddItem ("MÉDICO LEGISTA-LEGISTA")
    LstObj.AddItem ("MÉDICO MASTOLOGISTA-CIRURGIÃO DE MAMA")
    LstObj.AddItem ("MÉDICO MILITAR")
    LstObj.AddItem ("MÉDICO NUCLEAR-MÉDICO EM MEDICINA NUCLEAR")
    LstObj.AddItem ("MÉDICO OTORRINOLARINGOLOGISTA-CIRURGIÃO OTORRINOLARINGOLOGISTA")
    LstObj.AddItem ("MÉDICO SANITARISTA-EPIDEMIOLOGISTA")
    LstObj.AddItem ("MÚSICO ARRANJADOR-ORQUESTRADOR")
    LstObj.AddItem ("MÚSICO INTÉRPRETE CANTOR POPULAR")
    LstObj.AddItem ("MÚSICO INTÉRPRETE INSTRUMENTISTA POPULAR")
    LstObj.AddItem ("NARRADOR EM PROGRAMAS DE RÁDIO E TELEVISÃO-NARRADOR ESPORTIVO")
    LstObj.AddItem ("NEFROLOGISTA-MÉDICO NEFROLOGISTA")
    LstObj.AddItem ("NEGOCIANTE (COMÉRCIO ATACADISTA)")
    LstObj.AddItem ("NEUROCIRURGIÃO PEDIÁTRICO")
    LstObj.AddItem ("NEUROFISIOLOGISTA-MÉDICO NEUROFISIOLOGISTA")
    LstObj.AddItem ("NEUROPEDIATRA")
    LstObj.AddItem ("NEUROPSICÓLOGO")
    LstObj.AddItem ("NIQUELADOR")
    LstObj.AddItem ("NOTIFICADOR")
    LstObj.AddItem ("NUMERÓLOGO")
    LstObj.AddItem ("NUMISMATA-COLECIONADOR DE SELOS E MOEDAS")
    LstObj.AddItem ("NUTRICIONISTA (SAÚDE PÚBLICA)-NUTRICIONISTA")
    LstObj.AddItem ("NUTROLOGISTA")
    LstObj.AddItem ("OBOOSAN")
    LstObj.AddItem ("OBSERVADOR (FUTEBOL)")
    LstObj.AddItem ("OBSTETRA")
    LstObj.AddItem ("OBÁ")
    LstObj.AddItem ("ODONTOLOGISTA LEGAL-CIRURGIÃO DENTISTA")
    LstObj.AddItem ("ODONTOPEDIATRA")
    LstObj.AddItem ("ODONTORADIOLOGISTA-CIRURGIÃO DENTISTA-RADIOLOGISTA")
    LstObj.AddItem ("ODONTÓLOGO")
    LstObj.AddItem ("ODONTÓLOGO (CIRURGIA E TRAUMATOLOGIA BUCOMAXILOFACIAL)")
    LstObj.AddItem ("ODONTÓLOGO-ENDODONTISTA")
    LstObj.AddItem ("ODONTÓLOGO DE SAÚDE PÚBLICA")
    LstObj.AddItem ("OFFICEBOY")
    LstObj.AddItem ("OFICIAL CARPINTEIRO")
    LstObj.AddItem ("OFICIAL DE ARBITRAGEM (FUTEBOL DE SALÃO)")
    LstObj.AddItem ("OFICIAL DE ARBITRAGEM (PÓLO AQUÁTICO)")
    LstObj.AddItem ("OFICIAL DE MANUTENÇÃO CIVIL-INSTALADOR DE MATERIAL ISOLANTE")
    LstObj.AddItem ("OFICIAL DE MESA (JUDÔ)")
    LstObj.AddItem ("OFICIAL DE QUADRA (BASQUETE)")
    LstObj.AddItem ("OFICIAL DO REGISTRO CIVIL DE PESSOAS JURIDICAS-REGISTRADOR CIVIL DE PESSOAS")
    LstObj.AddItem ("OFICIAL DO REGISTRO CIVIL DE PESSOAS NATURAIS-REGISTRADOR CIVIL DE PESSOAS")
    LstObj.AddItem ("OFICIAL DO REGISTRO DE DISTRIBUIÇÕES")
    LstObj.AddItem ("OFICIAL DO REGISTRO DE IMÓVEIS-REGISTRADOR IMOBILIÁRIO")
    LstObj.AddItem ("OFICIAL DO REGISTRO DE TÍTULOS E DOCUMENTOS")
    LstObj.AddItem ("OFICIAL ENCARREGADO DE PAINEL DE ADVERTÊNCIA")
    LstObj.AddItem ("OFICIAL GENERAL DO EXÉRCITO-MARECHAL")
    LstObj.AddItem ("OFICIAL LEGISLATIVO")
    LstObj.AddItem ("OFICIAL MAIOR")
    LstObj.AddItem ("OFICIAL SUPERIOR DE MÁQUINAS DA MARINHA MERCANTE-CHEFE DE MÁQUINAS DA MARINHA")
    LstObj.AddItem ("OFTALMOLOGISTA")
    LstObj.AddItem ("OLEIRO EM TORNO DE PEDAL")
    LstObj.AddItem ("ONCOLOGISTA")
    LstObj.AddItem ("OPERADOR AUXILIAR DE DESTILAÇÃO")
    LstObj.AddItem ("OPERADOR BRITADOR")
    LstObj.AddItem ("OPERADOR DE ACABAMENTO (INDÚSTRIA GRÁFICA)")
    LstObj.AddItem ("OPERADOR DE ACABAMENTO DE PEÇAS FUNDIDAS-AJUDANTE DE ACABAMENTO DE FUNDIÇÃO")
    LstObj.AddItem ("OPERADOR DE ACIARIA (BASCULAMENTO DE CONVERTEDOR)-OPERADOR DE BASCULAMENTO")
    LstObj.AddItem ("OPERADOR DE ACIARIA (DESSULFURAÇÃO DE GUSA)")
    LstObj.AddItem ("OPERADOR DE ACIARIA (RECEBIMENTO DE GUSA)")
    LstObj.AddItem ("OPERADOR DE ADEGAS")
    LstObj.AddItem ("OPERADOR MAQUINAS")
    LstObj.AddItem ("OPERADOR PAINEL")
    LstObj.AddItem ("PADEIRO CONFEITEIRO")
    LstObj.AddItem ("PADIOLEIRO-ENFERMEIRO")
    LstObj.AddItem ("PADRONISTA DE CHAPÉUS")
    LstObj.AddItem ("PADRONIZADOR DE VELAS DE EMBARCAÇÕES, TOLDOS E BARRACAS")
    LstObj.AddItem ("PAGINADOR-CHAPISTA PAGINADOR")
    LstObj.AddItem ("PAISAGISTA")
    LstObj.AddItem ("PAJEM (BABY-SITTER EM INÍCIO DE CARREIRA)")
    LstObj.AddItem ("PALECIONADOR DE COUROS E PELES-AMACIADOR DE COUROS E PELES")
    LstObj.AddItem ("PALEETNÓLOGO-ANTROPÓLOGO")
    LstObj.AddItem ("PALEONTÓLOGO")
    LstObj.AddItem ("PANIFICADOR")
    LstObj.AddItem ("PARADISTA")
    LstObj.AddItem ("PARAMENTEIRO-ALFAITE")
    LstObj.AddItem ("PARAPSICÓLOGO-PARANORMAL")
    LstObj.AddItem ("PARTEIRA PRÁTICA")
    LstObj.AddItem ("PARTIDOR JUDICIAL")
    LstObj.AddItem ("PASSADEIRA DE PEÇAS CONFECCIONADAS-COLADEIRA (CONFECÇÃO EM SÉRIE)")
    LstObj.AddItem ("PASSADOR DE GUARNIÇÃO")
    LstObj.AddItem ("PASSADOR DE ROUPAS EM MANEQUIM")
    LstObj.AddItem ("PASSADOR DE TECIDOS")
    LstObj.AddItem ("PASTEURIZADOR-OPERADOR DE MÁQUINA DE PASTEURIZAR")
    LstObj.AddItem ("PATOLOGISTA-MÉDICO ANATOMOPATOLOGISTA")
    LstObj.AddItem ("PATOLOGISTA BUCAL-CIRURGIÃO DENTISTA")
    LstObj.AddItem ("PATOLOGISTA CLÍNICO")
    LstObj.AddItem ("PATROLEIRO DE TERRAPLANAGEM")
    LstObj.AddItem ("PATRÃO DE PESCA DE ALTO-MAR")
    LstObj.AddItem ("PATRÃO DE PESCA NA NAVEGAÇÃO INTERIOR")
    LstObj.AddItem ("PEDAGOGO-AUXILIAR DE ORIENTAÇÃO PEDAGÓGICA")
    LstObj.AddItem ("PEDIATRA")
    LstObj.AddItem ("PEDICURO")
    LstObj.AddItem ("PEDREIRO DE CHAMINÉS-PEDREIRO (CHAMINÉS INDUSTRIAIS)")
    LstObj.AddItem ("PEDREIRO DE CONSERVAÇÃO DE VIAS PERMANENTES (EXCETO TRILHOS)")
    LstObj.AddItem ("PEDREIRO DE EDIFICAÇÕES-ALVANEL")
    LstObj.AddItem ("PEDREIRO DE FORNO, REFRATARISTA (PEDREIRO)-PEDREIRO (MATERIAL REFRATÁRIO)")
    LstObj.AddItem ("PEDREIRO DE MINERAÇÃO-PEDREIRO (MINERAÇÃO)")
    LstObj.AddItem ("PEDREIRO DE REFORMA GERAL")
    LstObj.AddItem ("PENALISTA")
    LstObj.AddItem ("PERFUMISTA-CRIADORES DE PERFUMES")
    LstObj.AddItem ("PERIODONTISTA")
    LstObj.AddItem ("PERITO AVALIADOR DE BENS MÓVEIS")
    LstObj.AddItem ("PERITO LIQUIDADOR(CONTADOR)")
    LstObj.AddItem ("PERITO MÉDICO-MÉDICO PERITO")
    LstObj.AddItem ("PERITO OFICIAL")
    LstObj.AddItem ("PESADOR")
    LstObj.AddItem ("PESCADOR INDUSTRIAL")
    LstObj.AddItem ("PESCADOR LAGOSTEIRO")
    LstObj.AddItem ("PESCADOR PROFISSIONAL")
    LstObj.AddItem ("PESQUISADOR DE CLÍNICA MÉDICA")
    LstObj.AddItem ("PESQUISADOR DE ENGENHARIA CIVIL-ENGENHEIRO PESQUISADOR (ENGENHARIA CIVIL)")
    LstObj.AddItem ("PESQUISADOR DE ENGENHARIA E TECNOLOGIA (Outras ÁREAS DA ENGENHARIA)")
    LstObj.AddItem ("PESQUISADOR DE ENGENHARIA ELÉTRICA E ELETRÔNICA-ENGENHEIRO PESQUISADOR")
    LstObj.AddItem ("PESQUISADOR DE ENGENHARIA MECÂNICA-ENGENHEIRO PESQUISADOR")
    LstObj.AddItem ("PESQUISADOR DE ENGENHARIA METALÚRGICA, DE MINAS E DE MATERIAIS")
    LstObj.AddItem ("PESQUISADOR DE ENGENHARIA QUÍMICA-ENGENHEIRO PESQUISADOR (ENGENHARIA QUÍMICA")
    LstObj.AddItem ("PESQUISADOR DE INFORMAÇÕES DE REDE-ANALISTA DE INFORMAÇÕES")
    LstObj.AddItem ("PESQUISADOR DE MEDICINA BÁSICA")
    LstObj.AddItem ("PESQUISADOR DE PREÇOS")
    LstObj.AddItem ("PESQUISADOR ECONÔMICO")
    LstObj.AddItem ("PESQUISADOR EM BIOLOGIA AMBIENTAL-ECOLOGISTA, ECÓLOGO")
    LstObj.AddItem ("PESQUISADOR EM BIOLOGIA DE MICROORGANISMOS E PARASITAS-BACTERIOLOGISTA")
    LstObj.AddItem ("PESQUISADOR EM BIOLOGIA VEGETAL-AGROSTÓLOGO")
    LstObj.AddItem ("PESQUISADOR EM CIÊNCIAS AGRONÔMICAS-PESQUISADOR DAS CIÊNCIAS AGRÁRIAS")
    LstObj.AddItem ("PESQUISADOR EM CIÊNCIAS DA COMPUTAÇÃO E INFORMÁTICA")
    LstObj.AddItem ("PESQUISADOR EM CIÊNCIAS DA EDUCAÇÃO")
    LstObj.AddItem ("PESQUISADOR EM CIÊNCIAS DA PESCA E AQÜICULTURA")
    LstObj.AddItem ("PESQUISADOR EM CIÊNCIAS DA TERRA E MEIO AMBIENTE")
    LstObj.AddItem ("PESQUISADOR EM CIÊNCIAS DA ZOOTECNIA")
    LstObj.AddItem ("PESQUISADOR EM CIÊNCIAS FLORESTAIS")
    LstObj.AddItem ("PESQUISADOR EM CIÊNCIAS SOCIAIS E HUMANAS")
    LstObj.AddItem ("PESQUISADOR EM ECONOMIA")
    LstObj.AddItem ("PESQUISADOR EM FÍSICA")
    LstObj.AddItem ("PESQUISADOR EM HISTÓRIA-HISTORIADOR")
    LstObj.AddItem ("PESQUISADOR EM MATEMÁTICA")
    LstObj.AddItem ("PESQUISADOR EM MEDICINA VETERINÁRIA")
    LstObj.AddItem ("PESQUISADOR EM METROLOGIA")
    LstObj.AddItem ("PESQUISADOR EM MÚSICA")
    LstObj.AddItem ("PESQUISADOR EM PSICOLOGIA")
    LstObj.AddItem ("PESQUISADOR EM QUÍMICA")
    LstObj.AddItem ("PESQUISADOR EM SAÚDE COLETIVA")
    LstObj.AddItem ("PETRÓGRAFO")
    LstObj.AddItem ("PEÃO DE BOIADEIRO")
    LstObj.AddItem ("PICHELEIRO")
    LstObj.AddItem ("PICOTADOR DE CARTÕES JACQUARD-PERFURADOR DE CARTÕES JACQUARD")
    LstObj.AddItem ("PICOTADOR DE FLANDRES")
    LstObj.AddItem ("PILOTO AGRÍCOLA")
    LstObj.AddItem ("PILOTO COMERCIAL (EXCETO LINHAS AÉREAS)-PILOTO COMERCIAL")
    LstObj.AddItem ("PILOTO COMERCIAL DE HELICÓPTERO (EXCETO LINHAS AÉREAS)")
    LstObj.AddItem ("PILOTO DE COMPETIÇÃO AUTOMOBILÍSTICA")
    LstObj.AddItem ("PILOTO DE LINHA AÉREA REGULAR")
    LstObj.AddItem ("PILOTO DE PROVAS-PILOTO DE ENSAIOS EM VÔO")
    LstObj.AddItem ("PILOTO DE ROV")
    LstObj.AddItem ("PILOTO DE TREM DE METRÔ-OPERADOR DE TREM DE METRÔ")
    LstObj.AddItem ("PILOTO FLUVIAL")
    LstObj.AddItem ("PINTOR (ARTES VISUAIS)")
    LstObj.AddItem ("PINTOR A PINCEL E ROLO (EXCETO OBRAS E ESTRUTURAS METÁLICAS)-PINTOR")
    LstObj.AddItem ("PINTOR DE CERÂMICA, A PINCEL-CERAMISTA FILETEIRO")
    LstObj.AddItem ("PINTOR DE VEÍCULOS (REPARAÇÃO)")
    LstObj.AddItem ("PINTOR ESPECIALIZADO EM PINTURA ACRÍLICA (VEÍCULOS)")
    LstObj.AddItem ("PINTOR INDUSTRIAL")
    LstObj.AddItem ("PINTOR POR IMERSÃO-PINTOR ESPECIALIZADO EM PINTURA ACRÍLICA")
    LstObj.AddItem ("PINTOR, A PISTOLA (EXCETO OBRAS E ESTRUTURAS METÁLICAS)-AJUDANTE DE PINTOR")
    LstObj.AddItem ("PIRANGUEIRO")
    LstObj.AddItem ("PIROTÉCNICO-ARREMATADOR DE FOGOS")
    LstObj.AddItem ("PISEIRO (PASTILHAS)")
    LstObj.AddItem ("PIZZAIOLO")
    LstObj.AddItem ("PLANEJADOR DE CONTROLE DE QUALIDADE")
    LstObj.AddItem ("PLANEJADOR DE INTERIORES")
    LstObj.AddItem ("PLANEJADOR DE MÍDIA")
    LstObj.AddItem ("PLANEJISTA")
    LstObj.AddItem ("PLATAFORMISTA (PETRÓLEO)-DESPACHANTE DE PLATAFORMA (PETRÓLEO)")
    LstObj.AddItem ("POCEIRO (EDIFICAÇÕES)-CACIMBEIRO(POÇO)")
    LstObj.AddItem ("POLICIAL RODOVIÁRIO FEDERAL-INSPETOR DE POLÍCIA RODOVIÁRIA FEDERAL")
    LstObj.AddItem ("POLIDOR DE CALÇADOS")
    LstObj.AddItem ("POLIDOR DE MÁRMORE E GRANITO (NA CONSTRUÇÃO)")
    LstObj.AddItem ("POLIDOR DE PEDRAS, A MÁQUINA")
    LstObj.AddItem ("POLIDOR DE RODAS DENTADAS A MÁQUINA")
    LstObj.AddItem ("POLIDOR DE VEÍULOS")
    LstObj.AddItem ("POLIDOR DE VIDROS E CRISTAIS")
    LstObj.AddItem ("POLÍCIA FLORESTAL E DE MANANCIAIS")
    LstObj.AddItem ("PORTEIRO")
    LstObj.AddItem ("PORTEIRO (HOTEL)-ATENDENTE DE PORTARIA DE HOTEL")
    LstObj.AddItem ("PORTEIRO DE EDIFÍCIOS")
    LstObj.AddItem ("PORTEIRO DE LOCAIS DE DIVERSÃO-AGENTE DE PORTARIA")
    LstObj.AddItem ("PORTUÁRIO")
    LstObj.AddItem ("PRATEADOR")
    LstObj.AddItem ("PRATEADOR DE ESPELHO")
    LstObj.AddItem ("PREFEITO")
    LstObj.AddItem ("PRENSADOR CERÂMICO")
    LstObj.AddItem ("PRENSADOR DE COUROS E PELES")
    LstObj.AddItem ("PRENSADOR DE FRUTAS (EXCETO OLEAGINOSAS)-OPERADOR DE PRENSADORA DE FRUTAS")
    LstObj.AddItem ("PRENSADOR DE SACOS")
    LstObj.AddItem ("PRENSADOR DE SEMENTES E FRUTAS OLEAGINOSAS")
    LstObj.AddItem ("PRENSISTA (OPERADOR DE PRENSA)-OPERADOR DE DESEMPENADEIRA")
    LstObj.AddItem ("PRENSISTA DE AGLOMERADOS-PRENSISTA DE AGLOMERADO DE MADEIRA")
    LstObj.AddItem ("PRENSISTA DE BORRACHA")
    LstObj.AddItem ("PRENSISTA DE LÂMINA DE MADEIRA")
    LstObj.AddItem ("PRENSISTA DE PLÁSTICO")
    LstObj.AddItem ("PRENSISTA DE REBOLO DE DIAMANTE")
    LstObj.AddItem ("PREPARADOR DE ADITIVOS E MASSAS REFRATÁRIAS-PREPARADOR DE ADITIVOS")
    LstObj.AddItem ("PREPARADOR DE ANÉIS DE PARAFINA")
    LstObj.AddItem ("PREPARADOR DE ATLETA")
    LstObj.AddItem ("PREPARADOR DE COUROS CURTIDOS")
    LstObj.AddItem ("PREPARADOR DE DRINQUES E BEBIDAS")
    LstObj.AddItem ("PREPARADOR DE ESMALTES (CERÂMICA)-PREPARADOR DE ESMALTE VÍTREO")
    LstObj.AddItem ("PREPARADOR DE ESTRUTURAS METÁLICAS-AJUDANTE DE ESTRUTURAS METÁLICAS")
    LstObj.AddItem ("PREPARADOR DE FOTOLITOS")
    LstObj.AddItem ("PREPARADOR DE FUMO NA FABRICAÇÃO DE CHARUTOS")
    LstObj.AddItem ("PREPARADOR DE GOMA PARA COLAGEM DE MADEIRA")
    LstObj.AddItem ("PREPARADOR DE INGREDIENTES (CONSERVAÇÃO DE ALIMENTOS)")
    LstObj.AddItem ("PREPARADOR DE LIGAS NA METALURGIA")
    LstObj.AddItem ("PREPARADOR DE LOTES E PACOTES-AUXILIAR DE CORTE")
    LstObj.AddItem ("PREPARADOR DE MASSA (FABRICAÇÃO DE VIDRO)-PREPARADOR DE COMPOSIÇÃO DE MATÉRIA")
    LstObj.AddItem ("PREPARADOR DE MASSA CERÂMICA-PREPARADOR DE BARBOTINA")
    LstObj.AddItem ("PREPARADOR DE MASSA REFRATÁRIA (REVESTIMENTO DE FORNO)")
    LstObj.AddItem ("PREPARADOR DE MASSAS ALIMENTÍCIAS-NA FABRICAÇÃO")
    LstObj.AddItem ("PREPARADOR DE MATRIZES DE CORTE E VINCO-ENRAMADOR GRÁFICO DE CORTE E VINCO")
    LstObj.AddItem ("PREPARADOR DE MISTURA ABRASIVA")
    LstObj.AddItem ("PREPARADOR DE MOLDES (CERÂMICA)")
    LstObj.AddItem ("PREPARADOR DE MOLDES DE FUNDIÇÃO, A MÁQUINA")
    LstObj.AddItem ("PREPARADOR DE MÁQUINAS DE FORJAR")
    LstObj.AddItem ("PREPARADOR DE PANELAS (LINGOTAMENTO)-AJUDANTE DE PREPARADOR DE LINGOTAMENTO")
    LstObj.AddItem ("PREPARADOR DE PEÇA PARA IMERSÃO")
    LstObj.AddItem ("PREPARADOR DE RAÇÕES-CONTROLADOR DE DOSADORES DE RAÇÕES")
    LstObj.AddItem ("PREPARADOR DE TELA SERIGRÁFICA PARA CERÂMICA")
    LstObj.AddItem ("PREPARADOR DE TINTAS (FÁBRICA DE TECIDOS)")
    LstObj.AddItem ("PREPARADOR DE TINTAS-COLORISTA")
    LstObj.AddItem ("PREPARADOR DE TORNO REVÓLVER")
    LstObj.AddItem ("PREPARADOR DE ÁREA DE CORRIDA")
    LstObj.AddItem ("PREPARADOR FISIOCORPORAL")
    LstObj.AddItem ("PREPOSTO DE LEILOEIRO")
    LstObj.AddItem ("PRESIDENTE DA REPÚBLICA")
    LstObj.AddItem ("PRESTIDIGITADOR")
    LstObj.AddItem ("PRIMEIRO-TENENTE DE POLÍCIA MILITAR")
    LstObj.AddItem ("PROCTOLOGISTA")
    LstObj.AddItem ("PROCURADOR AUTÁRQUICO")
    LstObj.AddItem ("PROCURADOR DA ASSISTÊNCIA JUDICIÁRIA")
    LstObj.AddItem ("PROCURADOR DA JUSTIÇA")
    LstObj.AddItem ("PROCURADOR DA REPÚBLICA")
    LstObj.AddItem ("PROCURADOR DE JUSTIÇA")
    LstObj.AddItem ("PROCURADOR DE JUSTIÇA MILITAR")
    LstObj.AddItem ("PROCURADOR DO ESTADO")
    LstObj.AddItem ("PROCURADOR DO MUNICÍPIO-PROCURADOR MUNICIPAL")
    LstObj.AddItem ("PROCURADOR DO TRABALHO")
    LstObj.AddItem ("PROCURADOR FEDERAL")
    LstObj.AddItem ("PROCURADOR FUNDACIONAL-PROCURADOR DE FUNDAÇÃO")
    LstObj.AddItem ("PROCURADOR REGIONAL DA REPÚBLICA")
    LstObj.AddItem ("PROCURADOR REGIONAL DO TRABALHO")
    LstObj.AddItem ("PRODUTOR DE ALGODÃO-COTONICULTOR-EMPREGADOR")
    LstObj.AddItem ("PRODUTOR DE AMENDOIM-PRODUTOR DA CULTURA DE AMENDOIM")
    LstObj.AddItem ("PRODUTOR DE CACAU-CACAUICULTOR-EMPREGADOR")
    LstObj.AddItem ("PRODUTOR DE CAFÉ")
    LstObj.AddItem ("PRODUTOR DE CANA-DE-AÇÚCAR-AGRICULTOR NA PRODUÇÃO DA CANA-DE-AÇÚCAR")
    LstObj.AddItem ("PRODUTOR DE COCO-PRODUTOR DA CULTURA DE COCO-DA-BAIA")
    LstObj.AddItem ("PRODUTOR DE COLZA-PRODUTOR DA CULTURA DE CANOLA-PRODUTOR DE CANOLA")
    LstObj.AddItem ("PRODUTOR DE CURAUÁ-PLANTADOR DE CURAUÁ")
    LstObj.AddItem ("PRODUTOR DE ERVA-MATE-MATEICULTOR-EMPREGADOR")
    LstObj.AddItem ("PRODUTOR DE ESPECIARIAS")
    LstObj.AddItem ("PRODUTOR DE FLORES DE CORTE-FLORICULTOR DE FLORES DE CORTE")
    LstObj.AddItem ("PRODUTOR DE FLORES EM VASO-FLORICULTOR DE FLORES EM VASO")
    LstObj.AddItem ("PRODUTOR DE FORRAÇÕES-FLORICULTOR DE FORRAÇÕES")
    LstObj.AddItem ("PRODUTOR DE FUMO-FUMICULTOR-EMPREGADOR")
    LstObj.AddItem ("PRODUTOR DE GIRASSOL-PRODUTOR DA CULTURA DE GIRASSOL")
    LstObj.AddItem ("PRODUTOR DE GUARANÁ-GUARANAICULTOR, GUARANAZEIRO-EMPREGADOR")
    LstObj.AddItem ("PRODUTOR DE HÚMUS DE MINHOCA")
    LstObj.AddItem ("PRODUTOR DE JUTA-JUTEIRO-CONTA PRÓPRIA")
    LstObj.AddItem ("PRODUTOR DE LINHAÇA, PRODUTOR DE LINHO-PRODUTOR DA CULTURA DE LINHO")
    LstObj.AddItem ("PRODUTOR DE MAMONA-PRODUTOR DA CULTURA DE MAMONA")
    LstObj.AddItem ("PRODUTOR DE MORANGO")
    LstObj.AddItem ("PRODUTOR DE PALMA")
    LstObj.AddItem ("PRODUTOR DE PLANTAS AROMÁTICAS E MEDICINAIS")
    LstObj.AddItem ("PRODUTOR DE PÊSSEGO")
    LstObj.AddItem ("PRODUTOR DE RÁDIO-PRODUTOR DE SOM (RÁDIO)")
    LstObj.AddItem ("PRODUTOR DE SOM (CINEMA)")
    LstObj.AddItem ("PRODUTOR DE SORGO")
    LstObj.AddItem ("PRODUTOR DE TEATRO-PRODUTOR DE SOM (TEATRO)")
    LstObj.AddItem ("PRODUTOR DE TELEVISÃO-PRODUTOR DE IMAGEM (TELEVISÃO)")
    LstObj.AddItem ("PRODUTOR DE TEXTO")
    LstObj.AddItem ("PRODUTOR NA OLERICULTURA DE LEGUMES-HORTICULTOR DE LEGUMES")
    LstObj.AddItem ("PRODUTOR NA OLERICULTURA DE RAÍZES, BULBOS E TUBÉRCULOS-BATATICULTOR")
    LstObj.AddItem ("PRODUTOR NA OLERICULTURA DE TALOS, FOLHAS E FLORES-ALFACEIRO")
    LstObj.AddItem ("PRODUTOR RURAL DE GADO DE CORTE")
    LstObj.AddItem ("PRODUTOR RURAL EM PECUÁRIA")
    LstObj.AddItem ("PROFESSOR DA ÁREA DE MEIO AMBIENTE")
    LstObj.AddItem ("PROFESSOR DAS SÉRIES INICIAIS, PROFESSOR DOS CICLOS INICIAIS")
    LstObj.AddItem ("PROFESSOR DE ANTROPOLOGIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE APRENDIZAGEM E TREINAMENTO COMERCIAL")
    LstObj.AddItem ("PROFESSOR DE ARQUITETURA")
    LstObj.AddItem ("PROFESSOR DE ARQUIVOLOGIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE ARTES NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE ARTES VISUAIS NO ENSINO SUPERIOR (ARTES PLÁSTICAS E MULTIMÍDIA)")
    LstObj.AddItem ("PROFESSOR DE ASTRONOMIA (ENSINO SUPERIOR)")
    LstObj.AddItem ("PROFESSOR DE BIBLIOTECONOMIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE BIOLOGIA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE CIÊNCIA POLÍTICA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE CIÊNCIAS BIOLÓGICAS DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE CIÊNCIAS NATURAIS NO ENSINO FUNDAMENTAL DE 5ª A 8ª SÉRIES")
    LstObj.AddItem ("PROFESSOR DE COMUNICAÇÃO SOCIAL DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE DANÇA-MAÎTRE DE BALLET")
    LstObj.AddItem ("PROFESSOR DE DIREITO DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE DISCIPLINAS PEDAGÓGICAS NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE EDUCAÇÃO ARTÍSTICA DO ENSINO FUNDAMENTAL")
    LstObj.AddItem ("PROFESSOR DE EDUCAÇÃO FÍSICA NA EDUCAÇÃO DE JOVENS E ADULTOS")
    LstObj.AddItem ("PROFESSOR DE EDUCAÇÃO FÍSICA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE EDUCAÇÃO FÍSICA NO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE ENFERMAGEM DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE ENGENHARIA")
    LstObj.AddItem ("PROFESSOR DE ENSINO PROFISSIONALIZANTE NO ENSINO DE NÍVEL MÉDIO")
    LstObj.AddItem ("PROFESSOR DE ESTATÍSTICA (NO ENSINO SUPERIOR)")
    LstObj.AddItem ("PROFESSOR DE FARMÁCIA E BIOQUÍMICA")
    LstObj.AddItem ("PROFESSOR DE FILOSOFIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE FILOSOFIA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE FISIOTERAPIA")
    LstObj.AddItem ("PROFESSOR DE FONOAUDIOLOGIA")
    LstObj.AddItem ("PROFESSOR DE FÍSICA (ENSINO SUPERIOR)")
    LstObj.AddItem ("PROFESSOR DE FÍSICA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE GEOFÍSICA")
    LstObj.AddItem ("PROFESSOR DE GEOGRAFIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE GEOGRAFIA NA EDUCAÇÃO DE JOVENS E ADULTOS")
    LstObj.AddItem ("PROFESSOR DE GEOGRAFIA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE GEOLOGIA")
    LstObj.AddItem ("PROFESSOR DE HISTÓRIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE HISTÓRIA NA EDUCAÇÃO DE JOVENS E ADULTOS")
    LstObj.AddItem ("PROFESSOR DE HISTÓRIA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE INFORMÁTICA (NO ENSINO SUPERIOR)")
    LstObj.AddItem ("PROFESSOR DE JORNALISMO")
    LstObj.AddItem ("PROFESSOR DE LINGÜÍSTICA E LINGÜÍSTICA APLICADA-PROFESSOR DE LINGÜÍSTICA")
    LstObj.AddItem ("PROFESSOR DE LINGÜÍSTICA ROMÂNICA")
    LstObj.AddItem ("PROFESSOR DE LITERATURA ALEMÃ")
    LstObj.AddItem ("PROFESSOR DE LITERATURA BRASILEIRA")
    LstObj.AddItem ("PROFESSOR DE LITERATURA COMPARADA")
    LstObj.AddItem ("PROFESSOR DE LITERATURA DE LÍNGUAS ESTRANGEIRAS MODERNAS")
    LstObj.AddItem ("PROFESSOR DE LITERATURA ESPANHOLA")
    LstObj.AddItem ("PROFESSOR DE LITERATURA FRANCESA")
    LstObj.AddItem ("PROFESSOR DE LITERATURA INGLESA")
    LstObj.AddItem ("PROFESSOR DE LITERATURA ITALIANA")
    LstObj.AddItem ("PROFESSOR DE LITERATURA PORTUGUESA")
    LstObj.AddItem ("PROFESSOR DE LÍNGUA ALEMÃ-PROFESSOR DE ALEMÃO")
    LstObj.AddItem ("PROFESSOR DE LÍNGUA E LITERATURA BRASILEIRA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE LÍNGUA ESPANHOLA-PROFESSOR DE ESPANHOL")
    LstObj.AddItem ("PROFESSOR DE LÍNGUA ESTRANGEIRA MODERNA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE LÍNGUA ESTRANGEIRA MODERNA NO ENSINO SUPLETIVO")
    LstObj.AddItem ("PROFESSOR DE LÍNGUA FRANCESA-PROFESSOR DE FRANCÊS")
    LstObj.AddItem ("PROFESSOR DE LÍNGUA INGLESA-PROFESSOR DE INGLÊS")
    LstObj.AddItem ("PROFESSOR DE LÍNGUA ITALIANA-PROFESSOR DE ITALIANO")
    LstObj.AddItem ("PROFESSOR DE LÍNGUA PORTUGUESA NO ENSINO SUPLETIVO DO ENSINO FUNDAMENTAL")
    LstObj.AddItem ("PROFESSOR DE LÍNGUAS ESTRANGEIRAS MODERNAS")
    LstObj.AddItem ("PROFESSOR DE MATEMÁTICA NA EDUCAÇÃO DE JOVENS E ADULTOS DO ENSINO FUNDAMENTAL")
    LstObj.AddItem ("PROFESSOR DE MATEMÁTICA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE MATEMÁTICA PURA (NO ENSINO SUPERIOR)-PROFESSOR DE ÁLGEBRA LINEAR")
    LstObj.AddItem ("PROFESSOR DE MEDICINA-PROFESSOR DE CLÍNICA CIRÚRGICA (ENSINO SUPERIOR)")
    LstObj.AddItem ("PROFESSOR DE MEDICINA VETERINÁRIA")
    LstObj.AddItem ("PROFESSOR DE MUSEOLOGIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE MÚSICA NO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE NUTRIÇÃO")
    LstObj.AddItem ("PROFESSOR DE NÍVEL MÉDIO NO ENSINO PROFISSIONALIZANTE")
    LstObj.AddItem ("PROFESSOR DE NÍVEL SUPERIOR NA EDUCAÇÃO INFANTIL (QUATRO A SEIS ANOS)")
    LstObj.AddItem ("PROFESSOR DE NÍVEL SUPERIOR NA EDUCAÇÃO INFANTIL (ZERO A TRÊS ANOS)")
    LstObj.AddItem ("PROFESSOR DE ODONTOLOGIA")
    LstObj.AddItem ("PROFESSOR DE Outras LÍNGUAS E LITERATURAS")
    LstObj.AddItem ("PROFESSOR DE PERÍCIA CONTÁBIL")
    LstObj.AddItem ("PROFESSOR DE PESQUISA OPERACIONAL (NO ENSINO SUPERIOR)")
    LstObj.AddItem ("PROFESSOR DE PORTUGUÊS-PROFESSOR DE LÍNGUA PORTUGUESA")
    LstObj.AddItem ("PROFESSOR DE PRÉ-ESCOLA")
    LstObj.AddItem ("PROFESSOR DE PSICOLOGIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE PSICOLOGIA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE QUÍMICA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE QUÍMICA ORGÂNICA (ENSINO SUPERIOR)")
    LstObj.AddItem ("PROFESSOR DE SEMIÓTICA")
    LstObj.AddItem ("PROFESSOR DE SERVIÇO SOCIAL DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE SOCIOLOGIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE SOCIOLOGIA NO ENSINO MÉDIO")
    LstObj.AddItem ("PROFESSOR DE SOROBÃ")
    LstObj.AddItem ("PROFESSOR DE SUPLÊNCIA DO ENSINO FUNDAMENTAL (PRIMEIRA A QUARTA SÉRIE)")
    LstObj.AddItem ("PROFESSOR DE TEATRO NO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR DE TECNOLOGIA E CÁLCULO TÉCNICO")
    LstObj.AddItem ("PROFESSOR DE TEORIA DA ADMINISTRAÇÃO")
    LstObj.AddItem ("PROFESSOR DE TEORIA DA LITERATURA")
    LstObj.AddItem ("PROFESSOR DE TEORIA ECONÔMICA")
    LstObj.AddItem ("PROFESSOR DE TEORIA MATEMÁTICA DE SISTEMAS (NO ENSINO SUPERIOR)")
    LstObj.AddItem ("PROFESSOR DE TERAPIA OCUPACIONAL")
    LstObj.AddItem ("PROFESSOR DE TÉCNICAS AGRÍCOLAS")
    LstObj.AddItem ("PROFESSOR DE TÉCNICAS COMERCIAIS E SECRETARIAIS")
    LstObj.AddItem ("PROFESSOR DE TÉCNICAS DE ENFERMAGEM")
    LstObj.AddItem ("PROFESSOR DE TÉCNICAS E RECURSOS AUDIOVISUAIS")
    LstObj.AddItem ("PROFESSOR DE TÉCNICAS INDUSTRIAIS")
    LstObj.AddItem ("PROFESSOR DE ZOOTECNIA DO ENSINO SUPERIOR")
    LstObj.AddItem ("PROFESSOR EM EDUCAÇÃO ESPECIAL DE DMU (DEFICIÊNCIAS MÚLTIPLAS)")
    LstObj.AddItem ("PROFESSOR ESPECIALIZADO EM DEFICIÊNCIA AUDITIVA E SURDOS")
    LstObj.AddItem ("PROFESSOR ESPECIALIZADO EM EXCEPCIONAIS")
    LstObj.AddItem ("PROFESSOR I-ENSINO FUNDAMENTAL")
    LstObj.AddItem ("PROFESSOR INSTRUTOR DE ENSINO E APRENDIZAGEM AGROFLORESTAL")
    LstObj.AddItem ("PROFESSOR INSTRUTOR DE ENSINO E APRENDIZAGEM EM SERVIÇOS")
    LstObj.AddItem ("PROFESSOR NA ÁREA DE DEFICIÊNCIA FÍSICA")
    LstObj.AddItem ("PROFESSOR PRÁTICO NO ENSINO PROFISSIONALIZANTE")
    LstObj.AddItem ("PROFESSOR SEM FORMAÇÃO PARA O MAGISTÉRIO")
    LstObj.AddItem ("PROFESSOR UNIVERSITÁRIO NA ÁREA DE DIDÁTICA")
    LstObj.AddItem ("PROFESSOR UNIVERSITÁRIO NA ÁREA DE ORIENTAÇÃO EDUCACIONAL")
    LstObj.AddItem ("PROFESSOR UNIVERSITÁRIO NA ÁREA DE PESQUISA EDUCACIONAL")
    LstObj.AddItem ("PROFESSOR UNIVERSITÁRIO NA ÁREA DE PRÁTICA DE ENSINO")
    LstObj.AddItem ("PROFESSOR-INSTRUTOR DE EDUCAÇÃO PROFISSIONAL INDUSTRIAL")
    LstObj.AddItem ("PROFESSORES DE CURSOS LIVRES")
    LstObj.AddItem ("PROFISSIONAL DE ATLETISMO-ATLETA DE TRIATLO")
    LstObj.AddItem ("PROFISSIONAL DE GOLFE")
    LstObj.AddItem ("PROFISSIONAL DE TRÁFEGO AÉREO")
    LstObj.AddItem ("PROGRAMADOR DE INTERNET")
    LstObj.AddItem ("PROGRAMADOR DE MULTIMÍDIA-PROGRAMADOR DE APLICATIVOS EDUCACIONAIS")
    LstObj.AddItem ("PROGRAMADOR DE MÁQUINAS-FERRAMENTA COM COMANDO NUMÉRICO")
    LstObj.AddItem ("PROGRAMADOR VISUAL GRÁFICO")
    LstObj.AddItem ("PROJECIONISTA")
    LstObj.AddItem ("PROJETISTA (ARQUITETO)")
    LstObj.AddItem ("PROJETISTA DE MOLDES")
    LstObj.AddItem ("PROJETISTA DE MÓVEIS")
    LstObj.AddItem ("PROJETISTA ELETROTÉCNICO")
    LstObj.AddItem ("PROJETISTA NA ARQUITETURA")
    LstObj.AddItem ("PROJETISTA NA CONSTRUÇÃO CIVIL")
    LstObj.AddItem ("PROMOTOR DE EVENTOS (TÉCNICOS EM TURISMO)-ORGANIZADOR DE EVENTO")
    LstObj.AddItem ("PROMOTOR DE JUSTIÇA")
    LstObj.AddItem ("PROMOTOR DE VENDAS")
    LstObj.AddItem ("PROMOTOR DE VENDAS ESPECIALIZADO")
    LstObj.AddItem ("PROMOTOR ESTETICISTA")
    LstObj.AddItem ("PROPRIETÁRIO-NA CRIAÇÃO DE COELHOS")
    LstObj.AddItem ("PROPRIETÁRIO DE GRANJA-NA CRIAÇÃO DE AVES")
    LstObj.AddItem ("PROSPECTOR DE MINÉRIOS")
    LstObj.AddItem ("PROTESISTA BUCOMAXILOFACIAL-CIRURGIÃO DENTISTA-PROTESIÓLOGO BUCOMAXILOFACIA")
    LstObj.AddItem ("PROTOTIPISTA (MARCENEIRO)")
    LstObj.AddItem ("PROTÉTICO DENTÁRIO")
    LstObj.AddItem ("PROVADOR DE CACAU-DEGUSTADOR DE DERIVADOS DE CACAU")
    LstObj.AddItem ("PROVADOR DE CHÁ-DEGUSTADOR DE CHÁ")
    LstObj.AddItem ("PROVADOR DE VINHOS")
    LstObj.AddItem ("PRÁTICO DE PORTOS DA MARINHA MERCANTE")
    LstObj.AddItem ("PSICANALISTA-ANALISTA(PSICANÁLISE)")
    LstObj.AddItem ("PSICOPEDAGOGO")
    LstObj.AddItem ("PSICÓLOGO DO ESPORTE-PSICÓLOGO DESPORTIVO")
    LstObj.AddItem ("PSICÓLOGO DO TRÂNSITO")
    LstObj.AddItem ("PSICÓLOGO ESCOLAR")
    LstObj.AddItem ("PSICÓLOGO HOSPITALAR")
    LstObj.AddItem ("PSICÓLOGO JURÍDICO")
    LstObj.AddItem ("PSICÓLOGO ORGANIZACIONAL-PSICÓLOGO DO TRABALHO")
    LstObj.AddItem ("PSICÓLOGO SOCIAL")
    LstObj.AddItem ("PSIQUIATRA")
    LstObj.AddItem ("PUBLICITÁRIO")
    LstObj.AddItem ("PUGILISTA DE LUTA LIVRE")
    LstObj.AddItem ("PULVERIZADOR DE METAL, A PISTOLA")
    LstObj.AddItem ("PÓS-PRODUTOR DE TV E VÍDEO")
    LstObj.AddItem ("QUARTEADOR EM MATADOURO")
    LstObj.AddItem ("QUEBRADOR-NA EXTRAÇÃO DE PEDRA")
    LstObj.AddItem ("QUEIJEIRO NA FABRICAÇÃO DE LATICÍNIO-AJUDANTE DE QUEIJEIRO")
    LstObj.AddItem ("QUELONICULTOR")
    LstObj.AddItem ("QUÍMICO DE LABORATÓRIOS DE SOLOS")
    LstObj.AddItem ("QUÍMICO TÊXTIL")
    LstObj.AddItem ("RACHADOR DE COUROS E PELES-EMBOCADOR")
    LstObj.AddItem ("RACHADOR DE LENHA PARA CARVÃO")
    LstObj.AddItem ("RADIOPERADOR")
    LstObj.AddItem ("RADIOTELEGRAFISTA-OPERADOR DE RADIOTELÉGRAFO")
    LstObj.AddItem ("RADIOTERAPEUTA")
    LstObj.AddItem ("RAIZEIRO-DR.RAIZ")
    LstObj.AddItem ("RALADOR DE MANDIOCA")
    LstObj.AddItem ("RAMICULTOR")
    LstObj.AddItem ("RANCHEIRO-NA CULTURA")
    LstObj.AddItem ("RASPADOR")
    LstObj.AddItem ("RASPADOR DE TACO")
    LstObj.AddItem ("RASQUETEADOR DE METAIS")
    LstObj.AddItem ("RASTILHEIRO")
    LstObj.AddItem ("REABILITADOR ORAL")
    LstObj.AddItem ("REABILITADOR ORAL-CIRURGIÃO DENTISTA")
    LstObj.AddItem ("REBAIXADOR DE COUROS-REBAIXADOR DE BASE (COUROS)")
    LstObj.AddItem ("REBARBADOR DE METAL-AJUDANTE DE REBARBAÇÃO (METAIS)")
    LstObj.AddItem ("REBITADOR A MARTELO PNEUMÁTICO")
    LstObj.AddItem ("REBITADOR, A MÃO-CRAVADOR DE METAIS")
    LstObj.AddItem ("REBOBINADOR NA FABRICAÇÃO DE PAPEL E PAPELÃO-OPERADOR DE REBOBINADEIRA")
    LstObj.AddItem ("REBORDADEIRA")
    LstObj.AddItem ("RECEBEDOR DE APOSTAS (LOTERIA)-CAIXA LOTÉRICO")
    LstObj.AddItem ("RECENSEADOR")
    LstObj.AddItem ("RECEPCIONISTA DE BANCO")
    LstObj.AddItem ("RECEPCIONISTA DE HOSPITAL")
    LstObj.AddItem ("RECEPCIONISTA DE HOTEL-GUEST RELATIONS")
    LstObj.AddItem ("RECEPCIONISTA DE SEGURO SAÚDE-ATENDENTE DE SEGURO SAÚDE")
    LstObj.AddItem ("RECEPCIONISTA, EM GERAL-AGENTE DE TRÁFEGO")
    LstObj.AddItem ("RECOZEDOR E NORMALIZADOR DE METAIS-NORMALIZADOR DE METAIS E DE COMPÓSITOS")
    LstObj.AddItem ("RECREADOR-GENTIL ORGANIZADOR-GO")
    LstObj.AddItem ("RECREADOR DE ACANTONAMENTO-CONSELHEIRO EM ACANTONAMENTO")
    LstObj.AddItem ("RECUPERADOR DE GUIAS E CILINDROS")
    LstObj.AddItem ("RECUPERADOR INTERNO")
    LstObj.AddItem ("REDATOR DE TEXTOS TÉCNICOS-GLOSSARISTA")
    LstObj.AddItem ("REDATORA DE PROMOÇAO")
    LstObj.AddItem ("REDEIRO (PESCA)")
    LstObj.AddItem ("REFILADOR GRÁFICO")
    LstObj.AddItem ("REFINADOR DE PASTA/ CELULOSE PARA FABRICAÇÃO DE PAPEL")
    LstObj.AddItem ("REFINADOR DE SAL")
    LstObj.AddItem ("REFINADOR DE ÓLEO E GORDURA")
    LstObj.AddItem ("REFLORESTADOR")
    LstObj.AddItem ("REFORMADOR DE PENTES (MÁQUINAS TÊXTEIS)")
    LstObj.AddItem ("REFORMADORA DE ROUPAS-COSTUREIRA DE REPARAÇÃO DE ROUPAS")
    LstObj.AddItem ("REFRATARISTA (CALDEIRA E TUBULAÇÕES)")
    LstObj.AddItem ("REGENTE INTERNO")
    LstObj.AddItem ("RELOJOEIRO (FABRICAÇÃO)")
    LstObj.AddItem ("RELOJOEIRO (REPARAÇÃO)")
    LstObj.AddItem ("REMENDEIRA")
    LstObj.AddItem ("REMETEDOR DE FIOS")
    LstObj.AddItem ("REPARADOR DE APARELHOS DE TELECOMUNICAÇÕES EM LABORATÓRIO")
    LstObj.AddItem ("REPARADOR DE APARELHOS ELETRODOMÉSTICOS (EXCETO IMAGEM E SOM)")
    LstObj.AddItem ("REPARADOR DE BICICLETAS")
    LstObj.AddItem ("REPARADOR DE EMPILHADEIRAS")
    LstObj.AddItem ("REPARADOR DE LINHAS ELÉTRICAS")
    LstObj.AddItem ("REPARADOR DE MÁQUINAS")
    LstObj.AddItem ("REPARADOR DE TRATORES-MECÂNICO DE MANUTENÇÃO DE TRATORES")
    LstObj.AddItem ("REPOSITOR DE MERCADORIAS-ARRUMADOR DE PRATELEIRAS-EM SUPERMERCADOS")
    LstObj.AddItem ("REPRESENTANTE COMERCIAL AUTÔNOMO")
    LstObj.AddItem ("REPRESENTANTE DE COBRANÇA")
    LstObj.AddItem ("REPRODUTOR DE CLICHÊ IMPRESSÃO (REPRODUÇÃO PLÁSTICA)")
    LstObj.AddItem ("REPÓRTER DE TELEVISÃO")
    LstObj.AddItem ("REPÓRTER ESPECIAL")
    LstObj.AddItem ("REPÓTER FOTOGRÁFICO-FOTOJORNALISTA")
    LstObj.AddItem ("RESPONSÁVEL TÉCNICO DA CALIBRAÇÃO METROLÓGICA")
    LstObj.AddItem ("RESPONSÁVEL TÉCNICO DE ENSAIOS METROLÓGICOS")
    LstObj.AddItem ("RESTAURADOR DE EDIFICAÇÕES")
    LstObj.AddItem ("RESTAURADOR DE INSTRUMENTOS MUSICAIS (EXCETO CORDAS ARCADAS)")
    LstObj.AddItem ("RESTAURADOR DE LIVROS E DOCUMENTOS-RESTAURADOR DE LIVROS")
    LstObj.AddItem ("RETIFICADOR CNC-OPERADOR DE RETIFICADORA COM COMANDO NUMÉRICO")
    LstObj.AddItem ("RETIFICADOR DE MOTORES DE VEÍCULOS")
    LstObj.AddItem ("RETIFICADOR, EM GERAL")
    LstObj.AddItem ("RETOCADOR CONVENCIONAL")
    LstObj.AddItem ("RETOCADOR DE PINTURA")
    LstObj.AddItem ("RETRATISTA")
    LstObj.AddItem ("REUMATOLOGISTA-MÉDICO REUMATOLOGISTA")
    LstObj.AddItem ("REVELADOR DE FILMES FOTOGRÁFICOS, EM CORES-FOTÓGRAFO LABORATORISTA FILMES")
    LstObj.AddItem ("REVELADOR DE FILMES FOTOGRÁFICOS, EM PRETO E BRANCO-FOTÓGRAFO LABORATORISTA")
    LstObj.AddItem ("REVESTIDOR DE INTERIORES (PAPEL, MATERIAL PLÁSTICO E EMBORRACHADOS)")
    LstObj.AddItem ("REVESTIDOR DE MÓVEIS DE MADEIRA")
    LstObj.AddItem ("REVESTIDOR DE SUPERFÍCIES DE CONCRETO")
    LstObj.AddItem ("REVISOR")
    LstObj.AddItem ("REVISOR CONTÁBIL")
    LstObj.AddItem ("REVISOR DE APARELHOS ELETRÔNICOS")
    LstObj.AddItem ("REVISOR DE APARELHOS TELEFÔNICOS")
    LstObj.AddItem ("REVISOR DE EQUIPAMENTOS (CONTROLE DE QUALIDADE)")
    LstObj.AddItem ("REVISOR DE FIOS (PRODUÇÃO TÊXTIL)-INSPETOR DE BOBINAS (PRODUÇÃO TÊXTIL)")
    LstObj.AddItem ("REVISOR DE LINHA DE MONTAGEM (APARELHOS ELETRÔNICOS)")
    LstObj.AddItem ("REVISOR DE PRODUÇÃO DE PEÇAS PARA BORDAR")
    LstObj.AddItem ("REVISOR DE SILK-SCREEN-INSPETOR DE ESTAMPARIA (PRODUÇÃO TÊXTIL)")
    LstObj.AddItem ("REVISOR DE TECIDOS CRUS-INSPETOR DE TECIDOS CRUS")
    LstObj.AddItem ("REVISOR TÊXTIL")
    LstObj.AddItem ("RISCADOR DE COPOS")
    LstObj.AddItem ("RISCADOR DE PALMILHAS")
    LstObj.AddItem ("RISCADOR DE TECIDOS")
    LstObj.AddItem ("RIZIPISCICULTOR")
    LstObj.AddItem ("ROBOTISTA (SOLDAGEM)")
    LstObj.AddItem ("RODOBOY")
    LstObj.AddItem ("ROMANCISTA")
    LstObj.AddItem ("ROMANEADOR")
    LstObj.AddItem ("ROTEIRISTA NA IMPRENSA")
    LstObj.AddItem ("ROTOGRAVADOR")
    LstObj.AddItem ("ROUPEIRO DE TEATRO")
    LstObj.AddItem ("ROUPEIRO DE TELEVISÃO")
    LstObj.AddItem ("SACRISTÃO-FISCAL DE CAPELA")
    LstObj.AddItem ("SALINEIRO (SAL MARINHO)")
    LstObj.AddItem ("SALSICHEIROS NA CONSERVAÇÃO DE ALIMENTOS")
    LstObj.AddItem ("SALTADOR-ACROBATA")
    LstObj.AddItem ("SALVA-VIDAS-GUARDA-VIDAS")
    LstObj.AddItem ("SAMBISTA")
    LstObj.AddItem ("SAPATEIRO MONTADOR")
    LstObj.AddItem ("SARGENTO BOMBEIRO MILITAR-SARGENTO DO CORPO DE BOMBEIROS MILITAR")
    LstObj.AddItem ("SARGENTO DA POLÍCIA MILITAR")
    LstObj.AddItem ("SECADOR DE AREIA")
    LstObj.AddItem ("SECADOR DE FUMO (EXCETO NA AGRICULTURA)")
    LstObj.AddItem ("SECADOR DE LÃ")
    LstObj.AddItem ("SECADOR DE MADEIRA-AJUDANTE DE ESTUFADOR (MADEIRA)")
    LstObj.AddItem ("SECADOR DE MALTE")
    LstObj.AddItem ("SECRETÁRIO ESTADUAL E DISTRITAL (SERVIÇO PÚBLICO ESTADUAL E DISTRITAL)")
    LstObj.AddItem ("SECRETÁRIO EXECUTIVO(GOVERNO)")
    LstObj.AddItem ("SECRETÁRIO MUNICIPAL (SERVIÇO PÚBLICO MUNICIPAL)")
    LstObj.AddItem ("SECRETÁRIO SÊNIOR")
    LstObj.AddItem ("SECRETÁRIO SÊNIOR BILÍNGÜE")
    LstObj.AddItem ("SECRETÁRIO TRILÍNGÜE DE PRESIDÊNCIA")
    LstObj.AddItem ("SECRETÁRIO-EXECUTIVO DE ENTIDADE RELIGIOSA")
    LstObj.AddItem ("SEGUNDO-TENENTE")
    LstObj.AddItem ("SEGUNDO OFICIAL DE MÁQUINAS DA MARINHA MERCANTE")
    LstObj.AddItem ("SEGUNDO OFICIAL DE NÁUTICA")
    LstObj.AddItem ("SEGUNDO OFICIAL DE NÁUTICA (COMANDANTE)")
    LstObj.AddItem ("SEGUNDO OFICIAL DE NÁUTICA (IMEDIATO)")
    LstObj.AddItem ("SEGUNDO-TENENTE DE POLÍCIA MILITAR")
    LstObj.AddItem ("SEGURANÇA PESSOAL")
    LstObj.AddItem ("SELADEIRA")
    LstObj.AddItem ("SELECIONADOR DE CAFÉ")
    LstObj.AddItem ("SELECIONADOR DE CALÇADOS")
    LstObj.AddItem ("SELECIONADOR DE SUCATAS")
    LstObj.AddItem ("SEMENTEIRO")
    LstObj.AddItem ("SENADOR")
    LstObj.AddItem ("SEPARADOR DE CORRESPONDÊNCIAS (CORREIOS E TELÉGRAFOS)")
    LstObj.AddItem ("SEPULTADOR-COVEIRO")
    LstObj.AddItem ("SERIGRAFISTA (GRÁFICO)")
    LstObj.AddItem ("SERIGRAFISTA-PINTOR DE LETREIROS")
    LstObj.AddItem ("SERIGRAFISTA EM VIDROS")
    LstObj.AddItem ("SERPENTEADOR")
    LstObj.AddItem ("SERPENTINEIRO")
    LstObj.AddItem ("SERRADOR (USINAGEM DA MADEIRA)")
    LstObj.AddItem ("SERRADOR DE BORDAS NO DESDOBRAMENTO DE MADEIRA-DESTOPADOR (MADEIRA)")
    LstObj.AddItem ("SERRADOR DE LENHA")
    LstObj.AddItem ("SERRADOR DE MADEIRA (SERRA CIRCULAR MÚLTIPLA)-AUXILIAR DE OPERADOR DE SERRA")
    LstObj.AddItem ("SERRADOR DE MADEIRA (SERRA DE FITA MÚLTIPLA)-ALIMENTADOR DE SERRA DE FITA")
    LstObj.AddItem ("SERRADOR DE PEDRA (EXTRAÇÃO)")
    LstObj.AddItem ("SERRADOR DE PEDRAS (BENEFICIAMENTO)")
    LstObj.AddItem ("SERRADOR DE TORAS")
    LstObj.AddItem ("SERRALHEIRO PREPARADOR")
    LstObj.AddItem ("SERVENTE DE LANCHE")
    LstObj.AddItem ("SERVENTE DE PEDREIRO")
    LstObj.AddItem ("SERVIÇOS GERAIS")
    LstObj.AddItem ("SEXADOR DE PINTOS-SEXADOR-SELECIONADOR DE PINTOS POR SEXO")
    LstObj.AddItem ("SILEIRO")
    LstObj.AddItem ("SINALEIRO DE CAMPO NAS OPERAÇÕES DE MÁQUINAS E EQUIPAMENTOS DE ELEVAÇÃO")
    LstObj.AddItem ("SISALEIRO")
    LstObj.AddItem ("SITIANTE-NA CRIAÇÃO DE ASININOS E MUARES")
    LstObj.AddItem ("SITIANTE-NA CRIAÇÃO DE CAPRINOS")
    LstObj.AddItem ("SITIANTE-NA CRIAÇÃO DE EQÜINOS")
    LstObj.AddItem ("SITIANTE NA CRIAÇÃO DE OVINOS-EMPREGADOR")
    LstObj.AddItem ("SOCIÓLOGO")
    LstObj.AddItem ("SOJICULTOR-PRODUTOR DA CULTURA DE SOJA-PRODUTOR DE SOJA")
    LstObj.AddItem ("SOLDADO BOMBEIRO MILITAR")
    LstObj.AddItem ("SOLDADO DA POLÍCIA MILITAR")
    LstObj.AddItem ("SOLDADOR A OXIGÊNIO")
    LstObj.AddItem ("SOLDADOR ALUMINOTÉRMICO EM CONSERVAÇÃO DE TRILHOS")
    LstObj.AddItem ("SOLDADOR DE VEÍCULOS")
    LstObj.AddItem ("SOLDADOR ELÉTRICO-OPERADOR DE MÁQUINA DE SOLDA ELÉTRICA")
    LstObj.AddItem ("SOLDADOR MANUAL")
    LstObj.AddItem ("SOLDADOR MECÂNICO")
    LstObj.AddItem ("SOMMALIER")
    LstObj.AddItem ("SONDADOR (POÇOS DE PETRÓLEO E GÁS)-CONDUTOR DE PERFURADORA DE PRECISÃO")
    LstObj.AddItem ("SONDADOR-NA MINERAÇÃO")
    LstObj.AddItem ("SONDADOR DE POÇOS (EXCETO DE PETRÓLEO E GÁS)-MAQUINISTA DE PERFURADORA")
    LstObj.AddItem ("SONDADOR DE POÇOS TUBULARES E SISTEMAS ROTATIVOS-OPERADOR DE SONDA ROTATIVA")
    LstObj.AddItem ("SOPRADOR DE CONVERTEDOR-LÍDER DE CONVERTEDOR")
    LstObj.AddItem ("SOPRADOR DE VIDRO (A MÁQUINA)")
    LstObj.AddItem ("SOPRADOR DE VIDRO (MATERIAL DE LABORATÓRIO)")
    LstObj.AddItem ("SOUND DESIGNER")
    LstObj.AddItem ("SUB-CHEFE DE MÁQUINAS DA MARINHA MERCANTE-PRIMEIRO OFICIAL DE MÁQUINAS")
    LstObj.AddItem ("SUBCHEFE DE GALVANIZAÇÃO")
    LstObj.AddItem ("SUBDIRETOR DE ENSINO PRIVADO")
    LstObj.AddItem ("SUBGERENTE DE HOTEL")
    LstObj.AddItem ("SUBGERENTE DE LOJA (OPERAÇÕES COMERCIAIS)")
    LstObj.AddItem ("SUBGERENTE DE OFICINA (ASSISTÊNCIA TÉCNICA)")
    LstObj.AddItem ("SUBGERENTE DE RESTAURANTE")
    LstObj.AddItem ("SUBGERENTE NOS TRANSPORTES")
    LstObj.AddItem ("SUBPROCURADOR DE JUSTIÇA MILITAR")
    LstObj.AddItem ("SUBPROCURADOR-GERAL DA REPÚBLICA")
    LstObj.AddItem ("SUBPROCURADOR-GERAL DO TRABALHO")
    LstObj.AddItem ("SUBSCRITOR ASSISTENTE DE SEGUROS")
    LstObj.AddItem ("SUBSECRETÁRIO DE ESTADO (SERVIÇO PÚBLICO FEDERAL)")
    LstObj.AddItem ("SUBTENENTE BOMBEIRO MILITAR-SUBTENENTE DO CORPO DE BOMBEIROS MILITAR")
    LstObj.AddItem ("SUBTENENTE DA POLÍCIA MILITAR")
    LstObj.AddItem ("SUINOCULTOR CRECHEIRO")
    LstObj.AddItem ("SUPERINTENDENTE DE CONTRATOS DE OPERAÇÕES DE OBRAS PÚBLICA E CIVIL")
    LstObj.AddItem ("SUPERINTENDENTE DE DESENVOLVIMENTO DE PRODUTOS E PROCESSOS")
    LstObj.AddItem ("SUPERINTENDENTE DE MANUTENÇÃO")
    LstObj.AddItem ("SUPERINTENDENTE DE OPERAÇÕES INDUSTRIAIS")
    LstObj.AddItem ("SUPERINTENDENTE DE SERVIÇOS CULTURAIS")
    LstObj.AddItem ("SUPERINTENDENTE DE SEÇÃO DE ESTUDOS ESPECIAIS")
    LstObj.AddItem ("SUPERINTENDENTE FINANCEIRO")
    LstObj.AddItem ("SUPERINTENDENTE TÉCNICO NO TRANSPORTE AQUAVIÁRIO-INSPETOR DE MANUTENÇÃO")
    LstObj.AddItem ("SUPERVISOR (INDÚSTRIA DE AUTOMOTORES E DE MATERIAL DE TRANSPORTE)")
    LstObj.AddItem ("SUPERVISOR DA ADMINISTRAÇÃO DE AEROPORTOS")
    LstObj.AddItem ("SUPERVISOR DA AQÜICULTURA-ENCARREGADO DA AQÜICULTURA")
    LstObj.AddItem ("SUPERVISOR DA CONFECÇÃO DE ARTEFATOS DE TECIDOS, COUROS E AFINS")
    LstObj.AddItem ("SUPERVISOR DA INDÚSTRIA DE BEBIDAS-MESTRE CERVEJEIRO")
    LstObj.AddItem ("SUPERVISOR DA INDÚSTRIA DE FUMO-ENCARREGADO DE ABRIDORES (FUMO)")
    LstObj.AddItem ("SUPERVISOR DA INDÚSTRIA DE MINERAIS NÃO METÁLICOS")
    LstObj.AddItem ("SUPERVISOR DAS ARTES GRÁFICAS (INDÚSTRIA EDITORIAL E GRÁFICA)")
    LstObj.AddItem ("SUPERVISOR DE ALTO-FORNO-MESTRE DE ALTO-FORNO")
    LstObj.AddItem ("SUPERVISOR DE ANDAR-ENCARREGADO DE ANDAR")
    LstObj.AddItem ("SUPERVISOR DE APOIO OPERACIONAL NA MINERAÇÃO")
    LstObj.AddItem ("SUPERVISOR DE BAR")
    LstObj.AddItem ("SUPERVISOR DE BOMBEIROS-ENCARREGADO DE BOMBEIROS")
    LstObj.AddItem ("SUPERVISOR DE CAIXAS E BILHETEIROS (EXCETO CAIXA DE BANCO)")
    LstObj.AddItem ("SUPERVISOR DE CARGA E DESCARGA-CHEFE DE ARMAZÉM (TÉCNICOS EM TRANSPORTES)")
    LstObj.AddItem ("SUPERVISOR DE CARPINTEIRO DE MANUTENÇÃO")
    LstObj.AddItem ("SUPERVISOR DE CENTRO DE CONTROLE (FERROVIA E METRÔ)")
    LstObj.AddItem ("SUPERVISOR DE COBRANÇA-CHEFE DE COBRANÇA")
    LstObj.AddItem ("SUPERVISOR DE COMPRAS-COORDENADOR DE COMPRAS")
    LstObj.AddItem ("SUPERVISOR DE CONSTRUÇÃO DE FORNOS")
    LstObj.AddItem ("SUPERVISOR DE CONSTRUÇÃO NAVAL-MESTRE (CONSTRUÇÃO NAVAL)")
    LstObj.AddItem ("SUPERVISOR DE CONSTRUÇÕES E MANUTENÇÃO")
    LstObj.AddItem ("SUPERVISOR DE CONTAS A PAGAR-ENCARREGADO DE CONTAS A PAGAR")
    LstObj.AddItem ("SUPERVISOR DE CONTROLE DE LINHAS FERROVIÁRIAS")
    LstObj.AddItem ("SUPERVISOR DE CONTROLE DE TRATAMENTO TÉRMICO")
    LstObj.AddItem ("SUPERVISOR DE CONTROLE PATRIMONIAL-CHEFE DE ADMINISTRAÇÃO PATRIMONIAL")
    LstObj.AddItem ("SUPERVISOR DE CORTE NA CONFECÇÃO DO VESTUÁRIO")
    LstObj.AddItem ("SUPERVISOR DE COSTURA DO VESTUÁRIO")
    LstObj.AddItem ("SUPERVISOR DE COZINHA")
    LstObj.AddItem ("SUPERVISOR DE CRÉDITO E COBRANÇA-ENCARREGADO DE CRÉDITO E COBRANÇA")
    LstObj.AddItem ("SUPERVISOR DE CÂMBIO-ENCARREGADO DE CÂMBIO")
    LstObj.AddItem ("SUPERVISOR DE DIGITAÇÃO E OPERAÇÃO-CHEFE DE DIGITAÇÃO")
    LstObj.AddItem ("SUPERVISOR DE EMPRESA AÉREA EM AEROPORTOS")
    LstObj.AddItem ("SUPERVISOR DE ENTREVISTADORES E RECENSEADORES-AGENTE DE COLETA SUPERVISOR")
    LstObj.AddItem ("SUPERVISOR DE EXPLORAÇÃO AGROPECUÁRIA-CAPATAZ DA EXPLORAÇÃO AGROPECUÁRIA")
    LstObj.AddItem ("SUPERVISOR DE EXPLORAÇÃO AGRÍCOLA-CAPATAZ DA EXPLORAÇÃO AGRÍCOLA")
    LstObj.AddItem ("SUPERVISOR DE EXPLORAÇÃO PECUÁRIA-CAPATAZ (CRIAÇÃO DE GADO BOVINO)")
    LstObj.AddItem ("SUPERVISOR DE EXTRAÇÃO DE SAL")
    LstObj.AddItem ("SUPERVISOR DE FABRICAÇÃO DE INSTRUMENTOS DE PRECISÃO-SUPERVISOR DA MECÂNICA")
    LstObj.AddItem ("SUPERVISOR DE FABRICAÇÃO DE INSTRUMENTOS MUSICAIS")
    LstObj.AddItem ("SUPERVISOR DE JOALHERIA-MESTRE (FABRICAÇÃO DE ARTIGOS DE OURIVESARIA)")
    LstObj.AddItem ("SUPERVISOR DE LABORATÓRIO FOTOGRÁFICO")
    LstObj.AddItem ("SUPERVISOR DE LINHAS DE ACABAMENTO")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO DE APARELHOS TÉRMICOS, DE CLIMATIZAÇÃO")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO DE BOMBAS, MOTORES, COMPRESSORES E EQUIPAMENTOS")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO DE MÁQUINAS GRÁFICAS-SUPERVISOR DE MANUTENÇÃO")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO DE MÁQUINAS INDUSTRIAIS TÊXTEIS-MESTRE DE MANUTENÇÃO")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO DE MÁQUINAS OPERATRIZES E DE USINAGEM")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO DE VEÍCULOS DE CARGA")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO DE VEÍCULOS DE PASSEIO")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO ELETROMECÂNICA INDUSTRIAL, COMERCIAL E PREDIAL")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO ELÉTRICA DE ALTA TENSÃO INDUSTRIAL")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO EM LUBRIFICAÇÃO DE VIAS PERMANENTES")
    LstObj.AddItem ("SUPERVISOR DE MANUTENÇÃO INDUSTRIAL-SUPERVISOR DE MANUTENÇÃO ELETROMECÂNICA")
    LstObj.AddItem ("SUPERVISOR DE MATERIAIS EM ALMOXARIFADO")
    LstObj.AddItem ("SUPERVISOR DE MONTAGEM")
    LstObj.AddItem ("SUPERVISOR DE MÁQUINA DE TERRAPLENAGEM")
    LstObj.AddItem ("SUPERVISOR DE OPERAÇÃO (INDÚSTRIA PETROQUÍMICA E CARBOQUÍMICA)-MESTRE")
    LstObj.AddItem ("SUPERVISOR DE OPERAÇÃO NA MANUTENÇÃO ELETROMECÂNICA")
    LstObj.AddItem ("SUPERVISOR DE OPERAÇÕES PORTUÁRIAS-CHEFE DE OPERAÇÕES PORTUÁRIAS")
    LstObj.AddItem ("SUPERVISOR DE OPERAÇÕES TURÍSTICAS")
    LstObj.AddItem ("SUPERVISOR DE ORÇAMENTO-CHEFE DE ORÇAMENTO")
    LstObj.AddItem ("SUPERVISOR DE PINTURA (TRATAMENTO DE SUPERFÍCIES)")
    LstObj.AddItem ("SUPERVISOR DE PRODUÇÃO (INDÚSTRIA DE MATERIAL ELÉTRICO E ELETRÔNICO)")
    LstObj.AddItem ("SUPERVISOR DE PRODUÇÃO DA INDÚSTRIA ALIMENTÍCIA-CHEFE")
    LstObj.AddItem ("SUPERVISOR DE PRODUÇÃO DE SÓLIDOS (PRODUÇÃO FARMACÊUTICA)")
    LstObj.AddItem ("SUPERVISOR DE PRODUÇÃO NA FABRICAÇÃO DE PRODUTOS DE CERÂMICA, PORCELANATOS")
    LstObj.AddItem ("SUPERVISOR DE PRODUÇÃO NA FABRICAÇÃO DE PRODUTOS DE VIDRO")
    LstObj.AddItem ("SUPERVISOR DE PRODUÇÃO QUÍMICA")
    LstObj.AddItem ("SUPERVISOR DE PRÉ-FREZADO DE CONFECÇÃO DE CALÇADOS")
    LstObj.AddItem ("SUPERVISOR DE PÁTIO E SUCATA")
    LstObj.AddItem ("SUPERVISOR DE RECEPCIONISTAS-CHEFE DE RECEPÇÃO")
    LstObj.AddItem ("SUPERVISOR DE RECEPÇÃO DE HOTEL")
    LstObj.AddItem ("SUPERVISOR DE RECUPERAÇÃO DE PRODUTOS QUÍMICOS")
    LstObj.AddItem ("SUPERVISOR DE REPAROS LINHAS FÉRREAS-CONTRAMESTRE DE CONSERVAÇÃO DE VIAS")
    LstObj.AddItem ("SUPERVISOR DE SERRARIA")
    LstObj.AddItem ("SUPERVISOR DE SEÇÃO DE SERVIÇOS GERAIS")
    LstObj.AddItem ("SUPERVISOR DE TELEFONISTAS-ENCARREGADO DE TELEFONISTAS")
    LstObj.AddItem ("SUPERVISOR DE TELEVENDAS")
    LstObj.AddItem ("SUPERVISOR DE TESOURARIA-CHEFE DE SERVIÇO FINANCEIRO")
    LstObj.AddItem ("SUPERVISOR DE TESOURARIA DE APOSTAS E JOGOS")
    LstObj.AddItem ("SUPERVISOR DE TRANSPORTE NA MINERAÇÃO-SUPERVISOR DE CARREGAMENTO DE MINÉRIOS")
    LstObj.AddItem ("SUPERVISOR DE TRENS")
    LstObj.AddItem ("SUPERVISOR DE TRÁFEGO RODOVIÁRIO")
    LstObj.AddItem ("SUPERVISOR DE TURNO (MINERAÇÃO)")
    LstObj.AddItem ("SUPERVISOR DE USINA DE CONCRETO-ENCARREGADO DE SETOR DE CONCRETO")
    LstObj.AddItem ("SUPERVISOR DE VENDAS DE SERVIÇOS")
    LstObj.AddItem ("SUPERVISOR DE VENDAS NO VAREJO")
    LstObj.AddItem ("SUPERVISOR DE VIGILANTES-INSPETOR DE SEGURANÇA")
    LstObj.AddItem ("SUPERVISOR DO SETOR DE EMBALAGEM")
    LstObj.AddItem ("SUPERVISOR FLORESTAL")
    LstObj.AddItem ("SUPERVISOR GERAL DE OPERAÇÃO (METRÔ)")
    LstObj.AddItem ("SUPERVISOR OPERACIONAL DE LAVANDERIA")
    LstObj.AddItem ("SUPERVISOR PEDAGÓGICO")
    LstObj.AddItem ("SUPERVISOR PROD.")
    LstObj.AddItem ("SUPERVISOR TÉCNICO OPERACIONAL DE SISTEMAS DE TELEVISÃO E PRODUTORAS DE VÍDEO")
    LstObj.AddItem ("SUPERVISORES DE MANUTENÇÃO DE MÁQUINAS E EQUIPAMENTOS COMERCIAIS E RESIDENCIAIS")
    LstObj.AddItem ("SURFASSAGISTA-CORTADOR DE CRISTAIS DE ÓPTICA")
    LstObj.AddItem ("SÍNDICO (EDIFÍCIOS)")
    LstObj.AddItem ("SÓCIO-PROPRIETÁRIO-NA CRIAÇÃO DE BICHO-DA-SEDA EMPREGADOR")
    LstObj.AddItem ("SÓCIO-PROPRIETÁRIO-NA CRIAÇÃO DE PEQUENOS ANIMAIS-EMPREGADOR")
    LstObj.AddItem ("SÓCIO-PROPRIETÁRIO DE PENSÃO-CONTA PRÓPRIA")
    LstObj.AddItem ("SÓCIO-PROPRIETÁRIO NA AGROPECUÁRIA-CONTA PRÓPRIA")
    LstObj.AddItem ("SÓCIO-PROPRIETÁRIO POLIVALENTE NA AGRICULTURA-EMPREGADOR")
    LstObj.AddItem ("SÓCIO-PRÓPRIETÁRIO-NA CRIAÇÃO DE ABELHAS-EMPREGADOR")
    LstObj.AddItem ("TABELIÃO DE CONTRATOS MARÍTIMOS")
    LstObj.AddItem ("TABELIÃO DE NOTAS-NOTÁRIO")
    LstObj.AddItem ("TABELIÃO DE PROTESTOS-TABELIÃO DE PROTESTO DE LETRAS E TÍTULOS")
    LstObj.AddItem ("TABELIÃO SUBSTITUTO")
    LstObj.AddItem ("TAIFEIRO")
    LstObj.AddItem ("TALABARTEIRO-EMPREGADOR(SELAS)")
    LstObj.AddItem ("TALHADOR DE ROUPAS")
    LstObj.AddItem ("TALHADOR EM AÇOUGUE")
    LstObj.AddItem ("TALHADOR EM MATADOURO")
    LstObj.AddItem ("TANATOPRAXISTA-AGENTE FUNERÁRIO-AGENTE FUNERÁRIO")
    LstObj.AddItem ("TAPECEIRO DE AVIÕES-ESTOFADOR DE AVIÕES")
    LstObj.AddItem ("TAPECEIRO DE MÓVEIS")
    LstObj.AddItem ("TAPECEIRO DE VEÍCULOS")
    LstObj.AddItem ("TAQUEIRO-COLOCADOR DE TACOS")
    LstObj.AddItem ("TAQUÍGRAFO REVISOR")
    LstObj.AddItem ("TARRAFEADOR NA PESCA DE PEIXES E CAMARÕES")
    LstObj.AddItem ("TAVERNEIRO")
    LstObj.AddItem ("TAXIDERMISTA")
    LstObj.AddItem ("TAXISTA")
    LstObj.AddItem ("TECELÃO (REDES)-TECEDOR DE REDES")
    LstObj.AddItem ("TECELÃO (TEAR AUTOMÁTICO)")
    LstObj.AddItem ("TECELÃO (TEAR JACQUARD)-OPERADOR DE TEAR DE JACQUARD")
    LstObj.AddItem ("TECELÃO (TEAR MECÂNICO DE MAQUINETA)-OPERADOR DE TEAR MECÂNICO DE MAQUINETA")
    LstObj.AddItem ("TECELÃO (TEAR MECÂNICO DE XADREZ)-OPERADOR DE TEAR MECÂNICO DE XADREZ")
    LstObj.AddItem ("TECELÃO (TEAR MECÂNICO LISO)-OPERADOR DE TEAR MECÂNICO LISO")
    LstObj.AddItem ("TECELÃO (TEAR MECÂNICO, EXCETO JACQUARD)-OPERADOR DE TEAR MECÂNICO")
    LstObj.AddItem ("TECELÃO DE MALHAS (MÁQUINA CIRCULAR)-OPERADOR DE MÁQUINA CIRCULAR DE MALHARIA")
    LstObj.AddItem ("TECELÃO DE MALHAS (MÁQUINA RETILÍNEA)-OPERADOR DE MÁQUINA RETILÍNEA DE MALHAR")
    LstObj.AddItem ("TECELÃO DE MALHAS, A MÁQUINA-ENFORMADOR DE MALHARIA")
    LstObj.AddItem ("TECELÃO DE MEIAS (MÁQUINA CIRCULAR)")
    LstObj.AddItem ("TECELÃO DE MEIAS (MÁQUINA RETILÍNEA)")
    LstObj.AddItem ("TECELÃO DE MEIAS, A MÁQUINA-ENFORMADOR DE MEIAS")
    LstObj.AddItem ("TECELÃO DE RENDAS")
    LstObj.AddItem ("TECELÃO DE TAPETES, A MÁQUINA-CONFECCIONADOR DE TAPETES E PASSADEIRAS")
    LstObj.AddItem ("TECELÃO DE TEAR DE FITA")
    LstObj.AddItem ("TECELÃO EXCLUSIVE DE TAPETES")
    LstObj.AddItem ("TECNÓLOGO DE ENGENHARIA RURAL")
    LstObj.AddItem ("TECNÓLOGO EM ELETRICIDADE-ENGENHEIRO OPERACIONAL EM ELETROTÉCNICA")
    LstObj.AddItem ("TECNÓLOGO EM ELETRÔNICA")
    LstObj.AddItem ("TECNÓLOGO EM PROCESSO DE PRODUÇÃO E USINAGEM")
    LstObj.AddItem ("TECNÓLOGO EM VITICULTURA E ENOLOGIA")
    LstObj.AddItem ("TELEFONISTA-MONITOR")
    LstObj.AddItem ("TELEFONISTA BILÍNGÜE")
    LstObj.AddItem ("TELEOPERADOR-OPERADOR BILÍNGÜE (TELEFONIA)")
    LstObj.AddItem ("TELEOPERADOR ATIVO(TELEMARKETING)")
    LstObj.AddItem ("TELEOPERADOR DE MARKETING (HÍBRIDO)")
    LstObj.AddItem ("TELEOPERADOR DE SUPORTE TÉCNICO (TELEMARKETING)")
    LstObj.AddItem ("TELEOPERADOR RECEPTIVO(TELEMARKETING)")
    LstObj.AddItem ("TELHADOR (TELHAS DE ARGILA E MATERIAS SIMILARES)")
    LstObj.AddItem ("TELHADOR (TELHAS DE CIMENTO-AMIANTO)")
    LstObj.AddItem ("TELHADOR (TELHAS METÁLICAS)")
    LstObj.AddItem ("TELHADOR (TELHAS PLÁTICAS)")
    LstObj.AddItem ("TELHEIRO")
    LstObj.AddItem ("TEMPERADOR DE METAIS E DE COMPÓSITOS-AJUDANTE DE TRATAMENTO TÉRMICO")
    LstObj.AddItem ("TEMPERADOR DE VIDRO-FORNEIRO TEMPERADOR")
    LstObj.AddItem ("TENENTE-BRIGADEIRO")
    LstObj.AddItem ("TENENTE-CORONEL")
    LstObj.AddItem ("TENENTE-CORONEL")
    LstObj.AddItem ("TENENTE DO CORPO DE BOMBEIROS MILITAR-PRIMEIRO-TENENTE BOMBEIRO MILITAR")
    LstObj.AddItem ("TENENTE-CORONEL BOMBEIRO MILITAR-TENENTE-CORONEL DO CORPO DE BOMBEIROS")
    LstObj.AddItem ("TENENTE-CORONEL DA POLÍCIA MILITAR")
    LstObj.AddItem ("TENISTA PROFISSIONAL")
    LstObj.AddItem ("TERAPEUTA")
    LstObj.AddItem ("TERAPEUTA MIO-FACIAL")
    LstObj.AddItem ("TERAPEUTA OCUPACIONAL-ESPECIALISTA EM ORIENTAÇÃO E MOBILIDADE DE DEFICIENTES")
    LstObj.AddItem ("TERAPEUTA ORIENTAL")
    LstObj.AddItem ("TERCEIRO-SARGENTO")
    LstObj.AddItem ("TERCEIRO-SARGENTO")
    LstObj.AddItem ("TERCEIRO-SARGENTO")
    LstObj.AddItem ("TESOUREIRO DE BANCO")
    LstObj.AddItem ("TIJOLEIRO")
    LstObj.AddItem ("TINGIDOR DE COUROS E PELES-ALVEJADOR DE COUROS")
    LstObj.AddItem ("TINGIDOR DE ROUPAS")
    LstObj.AddItem ("TINGIDOR DE TECIDOS")
    LstObj.AddItem ("TIPÓGRAFO CHAPISTA")
    LstObj.AddItem ("TIRADOR DE LEITE-PRODUTOR")
    LstObj.AddItem ("TIRADOR DE MACHOS-NA FUNDIÇÃO")
    LstObj.AddItem ("TISIOLOGISTA")
    LstObj.AddItem ("TITERITEIRO-BONEQUEIRO")
    LstObj.AddItem ("TOMATECULTOR")
    LstObj.AddItem ("TONELEIRO")
    LstObj.AddItem ("TONY DE SOIRÉE")
    LstObj.AddItem ("TOPÓGRAFO")
    LstObj.AddItem ("TOQUEIRO-SERINGUEIRO")
    LstObj.AddItem ("TORNEIRO (LAVRA DE PEDRA)")
    LstObj.AddItem ("TORNEIRO CERAMISTA")
    LstObj.AddItem ("TORNEIRO CNC-OPERADOR DE TORNO COM COMANDO NUMÉRICO")
    LstObj.AddItem ("TORNEIRO MECÂNICO")
    LstObj.AddItem ("TORNEIRO NA USINAGEM CONVENCIONAL DE MADEIRA")
    LstObj.AddItem ("TORNEIRO REPUXADOR")
    LstObj.AddItem ("TORRADOR DE CACAU-OPERADOR DE MÁQUINA DE TORREFAÇÃO DE CACAU")
    LstObj.AddItem ("TORRADOR DE CAFÉ")
    LstObj.AddItem ("TORRADOR DE CHÁ")
    LstObj.AddItem ("TORRISTA (PETRÓLEO)-PREPARADOR E INSTALADOR DE LODO PARA SONDAGEM")
    LstObj.AddItem ("TOSADOR DE ANIMAIS DOMÉSTICOS")
    LstObj.AddItem ("TOUCINHEIRO NA CONSERVAÇÃO DE ALIMENTOS")
    LstObj.AddItem ("TRABALHADOR DA AVICULTURA DE CORTE-AVICULTOR DE CORTE")
    LstObj.AddItem ("TRABALHADOR DA AVICULTURA DE POSTURA-AVICULTOR DE POSTURA")
    LstObj.AddItem ("TRABALHADOR DA CRIAÇÃO DE OSTRAS")
    LstObj.AddItem ("TRABALHADOR DA CULTURA DE ALGODÃO-APANHADOR DE ALGODÃO")
    LstObj.AddItem ("TRABALHADOR DA CULTURA DE ARROZ-ARROZEIRO-NA CULTURA-CONTA PRÓPRIA")
    LstObj.AddItem ("TRABALHADOR DA CULTURA DE CAFÉ-APANHADOR DE CAFÉ")
    LstObj.AddItem ("TRABALHADOR DA CULTURA DE CANA-DE-AÇÚCAR-COLHEDOR DE CANA-DE-AÇÚCAR")
    LstObj.AddItem ("TRABALHADOR DA CULTURA DE FUMO-COLHEDOR DE FUMO")
    LstObj.AddItem ("TRABALHADOR DA CULTURA DE GUARANÁ-COLHEDOR DE GUARANÁ")
    LstObj.AddItem ("TRABALHADOR DA CULTURA DE MILHO E SORGO-PLANTADOR DE MILHO E SORGO")
    LstObj.AddItem ("TRABALHADOR DA CULTURA DE PLANTAS AROMÁTICAS E MEDICINAIS")
    LstObj.AddItem ("TRABALHADOR DA CULTURA DO RAMI-BAGACEIRO DE RAMI, BATEDOR DE RAMI")
    LstObj.AddItem ("TRABALHADOR DA CUNICULTURA-CUNICULTOR-EXCLUSIVE CONTA PRÓPRIA E EMPREGADOR")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE ANDIROBA-AJUNTADOR DE ANDIROBA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE AÇAÍ-AÇAIZEIRO")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE BABAÇU-APANHADOR DE BABAÇU")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE BACABA-APANHADOR DE BACABA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE BURITI-AJUNTADOR DE BURITI")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE CARNAÚBA-APARADOR-NA EXTRAÇÃO DA CARNAÚBA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE CASTANHA-CASTANHEIRO")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE COCO-DA-PRAIA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE COPAÍBA-APARADOR DE ÓLEO DE COPAÍBA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE CROAPÉ")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE ESPÉCIES PRODUTORAS DE GOMAS NÃO ELÁSTICAS")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE MURUMURU")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE OITICICA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE OURICURI-AJUNTADOR DE OURICURI")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE PAU-PARA-TUDO")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE PEQUI-PEQUIZEIRO")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE PIAÇAVA-AMARRADOR DE PIAÇAVA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE PINHÃO-CATADOR DE PINHÃO")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE PUPUNHA-PALMITEIRO")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE PÃINA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE SUCURUBA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE TATAJUBA")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE TIMBÓ")
    LstObj.AddItem ("TRABALHADOR DA EXPLORAÇÃO DE TUCUM")
    LstObj.AddItem ("TRABALHADOR DA EXTRAÇÃO DE PEDRAS ABRASIVAS")
    LstObj.AddItem ("TRABALHADOR DA EXTRAÇÃO DE SUBSTÂNCIAS TÓXICAS")
    LstObj.AddItem ("TRABALHADOR DA FABRICAÇÃO DE MUNIÇÃO E EXPLOSIVOS")
    LstObj.AddItem ("TRABALHADOR DA FABRICAÇÃO DE PEDRAS ARTIFICIAIS-FUNDIDOR DE PEDRAS")
    LstObj.AddItem ("TRABALHADOR DA FABRICAÇÃO DE RESINAS E VERNIZES-OPERADOR DE FABRICAÇÃO")
    LstObj.AddItem ("TRABALHADOR DA MATECULTURA")
    LstObj.AddItem ("TRABALHADOR DA PREPARAÇÃO DE MELADO E ESSÊNCIA (FUMO)")
    LstObj.AddItem ("TRABALHADOR DA SUINOCULTURA-SUINOCULTOR-EXCLUSIVE CONTA PRÓPRIA")
    LstObj.AddItem ("TRABALHADOR DE CONFECÇÕES DE BIJOUTERIAS E JÓIAS DE FANTASIA")
    LstObj.AddItem ("TRABALHADOR DE FABRICAÇÃO DE BOLAS DE COURO")
    LstObj.AddItem ("TRABALHADOR DE FABRICAÇÃO DE COMPRIMIDOS E DRÁGEAS")
    LstObj.AddItem ("TRABALHADOR DE FABRICAÇÃO DE MARGARINA")
    LstObj.AddItem ("TRABALHADOR DE FABRICAÇÃO DE SORVETE-SORVETEIRO")
    LstObj.AddItem ("TRABALHADOR DE FABRICAÇÃO DE TINTAS-MISTURADOR DE TINTAS")
    LstObj.AddItem ("TRABALHADOR DE LINHA FÉRREA")
    LstObj.AddItem ("TRABALHADOR DE MANUTENÇÃO E PREPARAÇÃO DE TOSQUEADEIRAS")
    LstObj.AddItem ("TRABALHADOR DE PECUÁRIA POLIVALENTE-ARRAÇOADOR (PECUÁRIA POLIVALENTE)")
    LstObj.AddItem ("TRABALHADOR DE PREPARAÇÃO DE PESCADOS (LIMPEZA)-TRABALHADOR DE LIMPEZA")
    LstObj.AddItem ("TRABALHADOR DE SERVIÇOS DE MANUTENÇÃO DE EDIFÍCIOS E LOGRADOUROS")
    LstObj.AddItem ("TRABALHADOR DE TAPETES DE NÓS, A MÃO")
    LstObj.AddItem ("TRABALHADOR DE TRATAMENTO DO LEITE E FABRICAÇÃO DE LATICÍNIOS E AFINS")
    LstObj.AddItem ("TRABALHADOR DO ACABAMENTO DE ARTEFATOS DE TECIDOS E COUROS")
    LstObj.AddItem ("TRABALHADOR DO BENEFICIAMENTO DE FUMO-FERMENTADOR DE FUMO")
    LstObj.AddItem ("TRABALHADOR DO PLANTIO E TRATO DE ÁRVORES ORNAMENTAIS")
    LstObj.AddItem ("TRABALHADOR EM CRIATÓRIOS DE ANIMAIS PRODUTORES DE VENENO-COBREIRO")
    LstObj.AddItem ("TRABALHADOR NA APICULTURA-APICULTOR-EXCLUSIVE CONTA PRÓPRIA E EMPREGADOR")
    LstObj.AddItem ("TRABALHADOR NA COLOCAÇÃO DE INSCRIÇÕES EM PEDRAS")
    LstObj.AddItem ("TRABALHADOR NA CONFECÇÃO DE PEÇAS DE COURO")
    LstObj.AddItem ("TRABALHADOR NA CONSERVAÇÃO DE EDIFÍCIOS")
    LstObj.AddItem ("TRABALHADOR NA CRIAÇÃO DE MEXILHÕES")
    LstObj.AddItem ("TRABALHADOR NA CRIAÇÃO DE RÃS")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DE AGAVE")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DE AMENDOIM")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DE CANOLA")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DE COCO-DA-BAÍA-COLHEDOR DE COCO")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DE DENDÊ-CORTADOR DE DENDÊ")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DE MAMONA-QUEBRADOR DE MAMONA")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DE PIMENTA-DO-REINO")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DE SOJA")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DO GIRASSOL")
    LstObj.AddItem ("TRABALHADOR NA CULTURA DO LINHO")
    LstObj.AddItem ("TRABALHADOR NA FABRICAÇÃO DE ARTEFATOS DE CIMENTO-TRABALHADOR DA ELABORAÇÃO")
    LstObj.AddItem ("TRABALHADOR NA FABRICAÇÃO DE ARTEFATOS DE CIMENTO AMIANTO")
    LstObj.AddItem ("TRABALHADOR NA FABRICAÇÃO DE REBOLOS")
    LstObj.AddItem ("TRABALHADOR NA JACARECULTURA")
    LstObj.AddItem ("TRABALHADOR NA LAVRA DE OURO")
    LstObj.AddItem ("TRABALHADOR NA MINHOCULTURA-MINHOQUEIRO-EXCLUSIVE CONTA PRÓPRIA E EMPREGADO")
    LstObj.AddItem ("TRABALHADOR NA OLERICULTURA (FRUTOS E SEMENTES)-TRABALHADOR DA CULTURA")
    LstObj.AddItem ("TRABALHADOR NA OLERICULTURA (LEGUMES)")
    LstObj.AddItem ("TRABALHADOR NA OLERICULTURA (RAÍZES, BULBOS E TUBÉRCULOS)")
    LstObj.AddItem ("TRABALHADOR NA OLERICULTURA (TALOS, FOLHAS E FLORES)-TRABALHADOR NA CULTURA")
    LstObj.AddItem ("TRABALHADOR NA OPERAÇÃO DE SISTEMA DE IRRIGAÇÃO LOCALIZADA (MICROASPERSÃO)")
    LstObj.AddItem ("TRABALHADOR NA OPERAÇÃO DE SISTEMA DE IRRIGAÇÃO POR ASPERSÃO (PIVÔ CENTRAL)")
    LstObj.AddItem ("TRABALHADOR NA OPERAÇÃO DE SISTEMAS CONVENCIONAIS DE IRRIGAÇÃO POR ASPERSÃO")
    LstObj.AddItem ("TRABALHADOR NA OPERAÇÃO DE SISTEMAS DE IRRIGAÇÃO E ASPERSÃO (CANHÃO)")
    LstObj.AddItem ("TRABALHADOR NA OPERAÇÃO DE SISTEMAS DE IRRIGAÇÃO POR SUPERFÍCIE E DRENAGEM")
    LstObj.AddItem ("TRABALHADOR NA PESCA DE CRUSTÁCEO")
    LstObj.AddItem ("TRABALHADOR NA PISCICULTURA")
    LstObj.AddItem ("TRABALHADOR NO CULTIVO DE ESPÉCIES FRUTÍFERAS RASTEIRAS")
    LstObj.AddItem ("TRABALHADOR NO CULTIVO DE FLORES E FOLHAGENS DE CORTE-FLORICULTOR NO CULTIVO")
    LstObj.AddItem ("TRABALHADOR NO CULTIVO DE FLORES EM VASO-FLORICULTOR NO CULTIVO DE FLORES")
    LstObj.AddItem ("TRABALHADOR NO CULTIVO DE FORRAÇÕES-FLORICULTOR NO CULTIVO DE FORRAGENS")
    LstObj.AddItem ("TRABALHADOR NO CULTIVO DE MUDAS-FLORICULTOR NO CULTIVO DE MUDAS")
    LstObj.AddItem ("TRABALHADOR NO CULTIVO DE PLANTAS ORNAMENTAIS-FLORICULTOR NO CULTIVO")
    LstObj.AddItem ("TRABALHADOR NO CULTIVO DE UVA DE VINHO E SUCO")
    LstObj.AddItem ("TRABALHADOR NO CULTIVO DE ÁRVORES FRUTÍFERAS-APANHADOR DE LARANJA")
    LstObj.AddItem ("TRABALHADOR POLIVALENTE DA CONFECÇÃO DE CALÇADOS")
    LstObj.AddItem ("TRABALHADOR POLIVALENTE DO CURTIMENTO DE COUROS E PELES")
    LstObj.AddItem ("TRABALHADOR RURAL-NA AGROPECUÁRIA-EXCLUSIVE EMPREGADOR")
    LstObj.AddItem ("TRABALHADOR SERICÍCOLA")
    LstObj.AddItem ("TRABALHADORES DE CONSERVAÇÃO DE RODOVIAS")
    LstObj.AddItem ("TRADUTOR PÚBLICO JURAMENTADO")
    LstObj.AddItem ("TRADUTOR SIMULTÂNEO")
    LstObj.AddItem ("TRANSFORMADOR DE TUBOS DE VIDRO-CURVADOR DE TUBOS DE VIDRO")
    LstObj.AddItem ("TRANSITÁRIO DE CARGAS")
    LstObj.AddItem ("TRANSPORTADOR DE MADEIRAS")
    LstObj.AddItem ("TRANÇADOR-NA FABRICAÇÃO DE CHAPÉUS DE PALHA")
    LstObj.AddItem ("TRANÇADOR DE CABOS DE AÇO-CABLEADOR (CABOS DE AÇO)")
    LstObj.AddItem ("TRANÇADOR DE COURO")
    LstObj.AddItem ("TRAPEZISTA")
    LstObj.AddItem ("TRATADOR DE ANIMAIS-CAPRINOS")
    LstObj.AddItem ("TRATADOR DE DOCUMENTOS (BIBLIOTECONOMIA)")
    LstObj.AddItem ("TRATORISTA")
    LstObj.AddItem ("TRATORISTA EXCLUSIVE NA AGROPECUÁRIA")
    LstObj.AddItem ("TRATORISTA FLORESTAL")
    LstObj.AddItem ("TRATORISTA OPERADOR DE SEMEADEIRA")
    LstObj.AddItem ("TRAUMATOLOGISTA")
    LstObj.AddItem ("TRAVESTI (PROFISSIONAIS DO SEXO)")
    LstObj.AddItem ("TRAÇADOR DE CALDEIRARIA")
    LstObj.AddItem ("TRAÇADOR DE ESTRUTURAS METÁLICAS")
    LstObj.AddItem ("TRAÇADOR DE PEDRAS")
    LstObj.AddItem ("TRAÇADOR DE VIDROS")
    LstObj.AddItem ("TREFILADOR DE BORRACHA-EXTRUSOR DE BORRACHA")
    LstObj.AddItem ("TREFILADOR DE METAIS PRECIOSOS, A MÁQUINA-TREFILADOR")
    LstObj.AddItem ("TREFILADOR DE METAIS, A MÁQUINA-ALAMBRADOR-NA FABRICAÇÃO DE ARAME")
    LstObj.AddItem ("TREINADOR (ASININOS E MUARES)")
    LstObj.AddItem ("TREINADOR (EQÜINOS)")
    LstObj.AddItem ("TREINADOR DE ANIMAIS (CIRCENSE)-DOMADOR DE ANIMAIS (CIRCENSE)")
    LstObj.AddItem ("TREINADOR DE ANIMAIS DOMÉSTICOS")
    LstObj.AddItem ("TREINADOR ESPORTIVO")
    LstObj.AddItem ("TREINADOR PROFISSIONAL DE FUTEBOL-AUXILIAR TÉCNICO (NO FUTEBOL)")
    LstObj.AddItem ("TRIADOR DE LÃ")
    LstObj.AddItem ("TRIADOR DE SUCATA (COOPERATIVA)")
    LstObj.AddItem ("TRICOTEIRO, A MÃO-TECELÃO DE MALHAS, A MÃO")
    LstObj.AddItem ("TRINCHADOR-DESCARNADOR DE COUROS E PELES, A MAQUINA")
    LstObj.AddItem ("TRITICULTOR")
    LstObj.AddItem ("TRITICULTOR-EMPREGADOR")
    LstObj.AddItem ("TROCADOR-COBRADOR DE TRANSPORTES COLETIVOS (EXCETO TREM)")
    LstObj.AddItem ("TROPEIRO-ARREADOR")
    LstObj.AddItem ("TROPEIRO NA CULTURA DE CACAU")
    LstObj.AddItem ("TROVADOR")
    LstObj.AddItem ("TRUQUEIRO (FERROVIAS)")
    LstObj.AddItem ("TURBINEIRO NA REFINAÇÃO DE AÇÚCAR")
    LstObj.AddItem ("TUXAUA-CACIQUE")
    LstObj.AddItem ("TÉCNICA DE CINEMA")
    LstObj.AddItem ("TÉCNICO DA RECEITA FEDERAL")
    LstObj.AddItem ("TÉCNICO DE APOIO AO USUÁRIO DE INFORMÁTICA (HELPDESK)-MONITORADOR DE SISTEMAS")
    LstObj.AddItem ("TÉCNICO DE APOIO EM PESQUISA E DESENVOLVIMENTO AGROPECUÁRIO FLORESTAL")
    LstObj.AddItem ("TÉCNICO DE APOIO EM PESQUISA E DESENVOLVIMENTO EM TELECOMUNICAÇÕES")
    LstObj.AddItem ("TÉCNICO DE CELULOSE E PAPEL")
    LstObj.AddItem ("TÉCNICO DE CONTABILIDADE")
    LstObj.AddItem ("TÉCNICO DE CONTROLADORIA")
    LstObj.AddItem ("TÉCNICO DE CONTROLE DE QUALIDADE")
    LstObj.AddItem ("TÉCNICO DE ENFERMAGEM OCUPACIONAL")
    LstObj.AddItem ("TÉCNICO DE ENFERMAGEM PSIQUIÁTRICA-TÉCNICO DE ENFERMAGEM EM SAÚDE MENTAL")
    LstObj.AddItem ("TÉCNICO DE FUNDIÇÃO EM SIDERURGIA-ASSISTENTE TÉCNICO DE FUNDIÇÃO")
    LstObj.AddItem ("TÉCNICO DE GARANTIA DA QUALIDADE-ANALISTA DE CONTROLE DE QUALIDADE")
    LstObj.AddItem ("TÉCNICO DE GEOLOGIA")
    LstObj.AddItem ("TÉCNICO DE GRAVAÇÃO (RÁDIO)")
    LstObj.AddItem ("TÉCNICO DE IDENTIFICAÇÃO (PAPILOSCOPISTA)")
    LstObj.AddItem ("TÉCNICO DE INSPEÇÃO DA INDÚSTRIA METALÚRGICA")
    LstObj.AddItem ("TÉCNICO DE LABORATÓRIO DE ANÁLISES FÍSICO-QUÍMICAS (MATERIAIS DE CONSTRUÇÃO)")
    LstObj.AddItem ("TÉCNICO DE LABORATÓRIO E FISCALIZAÇÃO DESPORTIVA")
    LstObj.AddItem ("TÉCNICO DE LABORATÓRIO INDUSTRIAL-AUXILIAR DE LABORATORISTA (INDÚSTRIA)")
    LstObj.AddItem ("TÉCNICO DE LAMINAÇÃO EM SIDERURGIA")
    LstObj.AddItem ("TÉCNICO DE LINGOTAMENTO")
    LstObj.AddItem ("TÉCNICO DE LINHAS DE ACABAMENTO EM SIDERURGIA-TÉCNICO DE ACABAMENTO")
    LstObj.AddItem ("TÉCNICO DE MANUTENÇÃO DE SISTEMAS E INSTRUMENTOS")
    LstObj.AddItem ("TÉCNICO DE MANUTENÇÃO INDUSTRIAL-TÉCNICO DE MANUTENÇÃO ELÉTRICA")
    LstObj.AddItem ("TÉCNICO DE MATÉRIA-PRIMA E MATERIAL-PROGRAMADOR E CONTROLADOR DE MATERIAIS")
    LstObj.AddItem ("TÉCNICO DE MÁQUINAS (A EXPLOSÃO)")
    LstObj.AddItem ("TÉCNICO DE MÁQUINAS ELETRÔNICAS")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÃO (QUÍMICA, PETROQUÍMICA E AFINS)")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÃO DE SISTEMA DE GERAÇÃO, TRANSMISSÃO E DISTRIBUIÇÃO")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÃO DE TRANSPORTE")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÃO DE ÁGUA E ESGOTO")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÃO ELETROTÉCNICA")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÕES DE SERVIÇOS DE MÁQUINAS E VEÍCULOS")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÕES E SERVIÇOS BANCÁRIOS-CRÉDITO IMOBILIÁRIO")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÕES E SERVIÇOS BANCÁRIOS-CRÉDITO RURAL")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÕES E SERVIÇOS BANCÁRIOS-CÂMBIO")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÕES E SERVIÇOS BANCÁRIOS-LEASING")
    LstObj.AddItem ("TÉCNICO DE OPERAÇÕES E SERVIÇOS BANCÁRIOS-RENDA FIXA E VARIÁVEL")
    LstObj.AddItem ("TÉCNICO DE ORIENTAÇÃO PROFISSIONAL")
    LstObj.AddItem ("TÉCNICO DE PAINEL DE CONTROLE-TÉCNICO DE CONTROLE INTERNO NA PRODUÇÃO")
    LstObj.AddItem ("TÉCNICO DE PROCESSO PETROQUÍMICO (OPERADOR DE EQUIPAMENTOS)")
    LstObj.AddItem ("TÉCNICO DE PROGRAMAÇÃO E CONTROLE DE SERVIÇO DE MANUTENÇÃO")
    LstObj.AddItem ("TÉCNICO DE PROJETO (ELETROTÉCNICO)")
    LstObj.AddItem ("TÉCNICO DE RECURSOS MINERAIS")
    LstObj.AddItem ("TÉCNICO DE REDE (TELECOMUNICAÇÕES)")
    LstObj.AddItem ("TÉCNICO DE REDUÇÃO NA SIDERURGIA (PRIMEIRA FUSÃO)")
    LstObj.AddItem ("TÉCNICO DE REFRATÁRIO EM SIDERURGIA")
    LstObj.AddItem ("TÉCNICO DE REFRIGERAÇÃO (INSTALAÇÃO)")
    LstObj.AddItem ("TÉCNICO DE RESSEGUROS")
    LstObj.AddItem ("TÉCNICO DE SANEAMENTO E CONTROLE AMBIENTAL")
    LstObj.AddItem ("TÉCNICO DE SEGUROS")
    LstObj.AddItem ("TÉCNICO DE SINISTROS")
    LstObj.AddItem ("TÉCNICO DE TEATRO")
    LstObj.AddItem ("TÉCNICO DE TELEFONIA")
    LstObj.AddItem ("TÉCNICO DE TELEPROCESSAMENTO-TÉCNICO DE COMUNICAÇÃO DE DADOS")
    LstObj.AddItem ("TÉCNICO DE TELEVISÃO")
    LstObj.AddItem ("TÉCNICO DE TEMPOS E MÉTODOS")
    LstObj.AddItem ("TÉCNICO DE TRANSMISSÃO (TELECOMUNICAÇÕES)-TÉCNICO DE MANUTENÇÃO")
    LstObj.AddItem ("TÉCNICO DE TRIBUTOS ESTADUAL")
    LstObj.AddItem ("TÉCNICO DE TRIBUTOS MUNICIPAL")
    LstObj.AddItem ("TÉCNICO DE UTILIDADE (PRODUÇÃO E DISTRIBUIÇÃO DE VAPOR, GASES, ÓLEOS")
    LstObj.AddItem ("TÉCNICO DE VENDAS")
    LstObj.AddItem ("TÉCNICO DE ÁUDIO (RÁDIO)")
    LstObj.AddItem ("TÉCNICO ELETRICISTA-TÉCNICO DE ELETRICIDADE")
    LstObj.AddItem ("TÉCNICO ELETRÔNICO DE MANUTENÇÃO INDUSTRIAL")
    LstObj.AddItem ("TÉCNICO ELETRÔNICO EM GERAL")
    LstObj.AddItem ("TÉCNICO EM ADMINISTRAÇÃO-CHEFE DE RECURSO DE GLOSA DE CONTAS DE CONVÊNIOS")
    LstObj.AddItem ("TÉCNICO EM ADMINISTRAÇÃO DE COMÉRCIO EXTERIOR")
    LstObj.AddItem ("TÉCNICO EM AGRIMENSURA")
    LstObj.AddItem ("TÉCNICO EM ANÁLISE DE CONTROLE DE PRODUÇÃO")
    LstObj.AddItem ("TÉCNICO EM AROMAS")
    LstObj.AddItem ("TÉCNICO EM ATENDIMENTO E VENDAS")
    LstObj.AddItem ("TÉCNICO EM AUTOMOBILÍSTICA-TÉCNICO AUTOMOTIVO")
    LstObj.AddItem ("TÉCNICO EM AÇÚCAR E ÁLCOOL")
    LstObj.AddItem ("TÉCNICO EM BIOTECNOLOGIA")
    LstObj.AddItem ("TÉCNICO EM CALDEIRARIA-TÉCNICO DE ENSAIOS MECÂNICOS (CALDEIRARIA)")
    LstObj.AddItem ("TÉCNICO EM CALIBRAÇÃO")
    LstObj.AddItem ("TÉCNICO EM CALÇADOS E ARTEFATOS DE COURO")
    LstObj.AddItem ("TÉCNICO EM CARCINICULTURA-TÉCNICO DE CAMARÃO")
    LstObj.AddItem ("TÉCNICO EM COMUNICAÇÃO (RELAÇÕES PÚBLICAS)")
    LstObj.AddItem ("TÉCNICO EM CONFECÇÕES DO VESTUÁRIO")
    LstObj.AddItem ("TÉCNICO EM CRIAÇÃO DE ANIMAIS DE LABORATÓRIO")
    LstObj.AddItem ("TÉCNICO EM CURTIMENTO (SUPERVISOR DE PRIMEIRA LINHA)-SUPERVISOR DE CURTIMENTO")
    LstObj.AddItem ("TÉCNICO EM DIREITOS AUTORAIS")
    LstObj.AddItem ("TÉCNICO EM ELETROMECÂNICA-AUXILIAR TÉCNICO DE INSTALAÇÕES ELETROMECÂNICAS")
    LstObj.AddItem ("TÉCNICO EM ESTATÍSTICA (ESCRITURÁRIO)-ESCRITURÁRIO EM ESTATÍSTICA")
    LstObj.AddItem ("TÉCNICO EM ESTRUTURAS METÁLICAS-INSPETOR DE EQUIPAMENTOS")
    LstObj.AddItem ("TÉCNICO EM FERRAMENTAS ELÉTRICAS-TÉCNICO DE MANUTENÇÃO ELÉTRICA DE MÁQUINA")
    LstObj.AddItem ("TÉCNICO EM GEODÉSIA E CARTOGRAFIA")
    LstObj.AddItem ("TÉCNICO EM GEOFÍSICA")
    LstObj.AddItem ("TÉCNICO EM GEOLOGIA")
    LstObj.AddItem ("TÉCNICO EM GEOQUÍMICA")
    LstObj.AddItem ("TÉCNICO EM GEOTECNIA")
    LstObj.AddItem ("TÉCNICO EM GRAVAÇÃO DE ÁUDIO-ASSISTENTE DE ESTÚDIO (GRAVAÇÃO DE ÁUDIO)")
    LstObj.AddItem ("TÉCNICO EM HEMOTRANSFUSÃO")
    LstObj.AddItem ("TÉCNICO EM HIDROGRAFIA-AUXILIAR TÉCNICO DE HIDROGRAFIA")
    LstObj.AddItem ("TÉCNICO EM HIGIENE DENTAL")
    LstObj.AddItem ("TÉCNICO EM HISTOLOGIA")
    LstObj.AddItem ("TÉCNICO EM IMUNOBIOLÓGICOS")
    LstObj.AddItem ("TÉCNICO EM INSTALAÇÃO DE EQUIPAMENTOS DE ÁUDIO-AUXILIAR DE INSTALAÇÃO")
    LstObj.AddItem ("TÉCNICO EM INSTRUMENTAÇÃO")
    LstObj.AddItem ("TÉCNICO EM LABORATÓRIO DE FARMÁCIA-MANIPULADOR EM LABORATÓRIO DE FARMÁCIA")
    LstObj.AddItem ("TÉCNICO EM MANUTENÇÃO DE AERONAVES")
    LstObj.AddItem ("TÉCNICO EM MANUTENÇÃO DE BALANÇAS")
    LstObj.AddItem ("TÉCNICO EM MANUTENÇÃO DE EQUIPAMENTOS DE INFORMÁTICA")
    LstObj.AddItem ("TÉCNICO EM MANUTENÇÃO DE EQUIPAMENTOS E INSTRUMENTOS MÉDICO-HOSPITALARES")
    LstObj.AddItem ("TÉCNICO EM MANUTENÇÃO DE HIDRÔMETROS")
    LstObj.AddItem ("TÉCNICO EM MANUTENÇÃO DE MÁQUINAS")
    LstObj.AddItem ("TÉCNICO EM MANUTENÇÃO DE SISTEMA HIDRÁULICO DE AERONAVES")
    LstObj.AddItem ("TÉCNICO EM MASTERIZAÇÃO DE ÁUDIO-ENGENHEIRO DE MASTER")
    LstObj.AddItem ("TÉCNICO EM MECATRÔNICA-AUTOMAÇÃO DA MANUFATURA-TÉCNICO EM AUTOMAÇÃO")
    LstObj.AddItem ("TÉCNICO EM MECATRÔNICA-ROBÓTICA")
    LstObj.AddItem ("TÉCNICO EM MIXAGEM DE ÁUDIO-MIXADOR")
    LstObj.AddItem ("TÉCNICO EM MUSEOLOGIA-TÉCNICO DE ARQUIVO (MUSEOLOGIA)")
    LstObj.AddItem ("TÉCNICO EM MÉTODOS ELETROGRÁFICOS EM ENCEFALOGRAFIA")
    LstObj.AddItem ("TÉCNICO EM MÉTODOS NÃO INVASIVOS EM CARDIOLOGIA")
    LstObj.AddItem ("TÉCNICO EM OPERAÇÃO DE EQUIPAMENTO DE EXIBIÇÃO DE TELEVISÃO")
    LstObj.AddItem ("TÉCNICO EM OPERAÇÃO DE EQUIPAMENTOS DE PRODUÇÃO PARA TELEVISÃO E PRODUTORAS")
    LstObj.AddItem ("TÉCNICO EM OPERAÇÃO DE EQUIPAMENTOS DE TRANSMISSÃO/ RECEPÇÃO DE TELEVISÃO")
    LstObj.AddItem ("TÉCNICO EM OSTRAS")
    LstObj.AddItem ("TÉCNICO EM OVINOCAPRINOCULTURA")
    LstObj.AddItem ("TÉCNICO EM PATOLOGIA CLÍNICA-ANALISTA DE LABORATÓRIO EM ANÁLISES CLÍNICAS")
    LstObj.AddItem ("TÉCNICO EM PESQUISA MINERAL-PROSPECTOR")
    LstObj.AddItem ("TÉCNICO EM PISCICULTURA")
    LstObj.AddItem ("TÉCNICO EM PLANEJAMENTO DE LAVRA DE MINAS")
    LstObj.AddItem ("TÉCNICO EM PLANEJAMENTO DE OBRAS DE INFRA-ESTRUTURA DE ESTRADAS")
    LstObj.AddItem ("TÉCNICO EM PODOLOGIA-PODÓLOGO")
    LstObj.AddItem ("TÉCNICO EM POLIMENTO DE SUPERFÍCIE ÓPTICA")
    LstObj.AddItem ("TÉCNICO EM PROCESSAMENTO MINERAL")
    LstObj.AddItem ("TÉCNICO EM PROGRAMAÇÃO DE COMPUTADOR")
    LstObj.AddItem ("TÉCNICO EM PROGRAMAÇÃO VISUAL")
    LstObj.AddItem ("TÉCNICO EM PROJETO DE AÚDIO")
    LstObj.AddItem ("TÉCNICO EM RANICULTURA")
    LstObj.AddItem ("TÉCNICO EM REPARAÇÃO DE MÁQUINAS FOTOGRÁFICAS")
    LstObj.AddItem ("TÉCNICO EM SECRETARIADO (PORTUGUÊS)")
    LstObj.AddItem ("TÉCNICO EM SEGURANÇA NO TRABALHO-TÉCNICO EM MEIO AMBIENTE, SEGURANÇA E SAÚDE")
    LstObj.AddItem ("TÉCNICO EM SOLDAGEM-METALÓGRAFO (TÉCNICO)")
    LstObj.AddItem ("TÉCNICO EM SONDAGEM (OBRAS DE SANEAMENTO)")
    LstObj.AddItem ("TÉCNICO EM SONORIZAÇÃO-OPERADOR DE MICROFONE (BOOM MAN)")
    LstObj.AddItem ("TÉCNICO EM SUPORTE DE DOCUMENTAÇÃO")
    LstObj.AddItem ("TÉCNICO EM TECLADO MUSICAL")
    LstObj.AddItem ("TÉCNICO EM TOMOGRAFIA")
    LstObj.AddItem ("TÉCNICO EM TRATAMENTO DE EFLUENTES-ANALISTA DE ESTAÇÃO DE TRATAMENTO")
    LstObj.AddItem ("TÉCNICO EM TURISMO-CONSULTOR DE TURISMO NACIONAL (TÉCNICO)")
    LstObj.AddItem ("TÉCNICO EM UTI")
    LstObj.AddItem ("TÉCNICO EM VIDROS")
    LstObj.AddItem ("TÉCNICO EM VITIVINICULTURA")
    LstObj.AddItem ("TÉCNICO EM ZOOTECNIA")
    LstObj.AddItem ("TÉCNICO EM ÓPTICA-CONTATÓLOGO")
    LstObj.AddItem ("TÉCNICO ESPECIALIZADO EM PRODUÇÃO MINERAL")
    LstObj.AddItem ("TÉCNICO GESSISTA")
    LstObj.AddItem ("TÉCNICO GRÁFICO-TÉCNICO DE ARTES GRÁFICAS")
    LstObj.AddItem ("TÉCNICO HIDROMETRISTA-TÉCNICO DE METEOROLOGIA")
    LstObj.AddItem ("TÉCNICO INSTRUMENTISTA")
    LstObj.AddItem ("TÉCNICO INSTRUMENTISTA (MANUTENÇÃO DE INSTRUMENTOS DE MEDIÇÃO E PRECISÃO)")
    LstObj.AddItem ("TÉCNICO MADEIREIRO")
    LstObj.AddItem ("TÉCNICO MECÂNICO (MOTORES)-INSPETOR DE MÁQUINAS E MOTORES")
    LstObj.AddItem ("TÉCNICO MECÂNICO (MÁQUINAS)-AUXILIAR TÉCNICO NA MECÂNICA DE MÁQUINAS")
    LstObj.AddItem ("TÉCNICO MECÂNICO AERONÁUTICO")
    LstObj.AddItem ("TÉCNICO MECÂNICO EM AR CONDICIONADO")
    LstObj.AddItem ("TÉCNICO MECÂNICO MONTADOR")
    LstObj.AddItem ("TÉCNICO MECÂNICO NA FABRICAÇÃO DE FERRAMENTAS-ESPECIALISTA EM FERRAMENTAS")
    LstObj.AddItem ("TÉCNICO MECÂNICO NA MANUTENÇÃO DE FERRAMENTAS-ESPECIALISTA EM FERRAMENTAS")
    LstObj.AddItem ("TÉCNICO MECÂNICO NA MONTAGEM DE MÁQUINAS, SISTEMAS E INSTRUMENTOS")
    LstObj.AddItem ("TÉCNICO MONTADOR DE AERONAVES")
    LstObj.AddItem ("TÉCNICO MOVELEIRO")
    LstObj.AddItem ("TÉCNICO NA EXTRAÇÃO DE PETRÓLEO E GÁS NATURAL")
    LstObj.AddItem ("TÉCNICO NAVAL")
    LstObj.AddItem ("TÉCNICO OPERACIONAL DE SERVIÇOS DE CORREIOS")
    LstObj.AddItem ("TÉCNICO OPTOMETRISTA")
    LstObj.AddItem ("TÉCNICO ORTOPÉDICO")
    LstObj.AddItem ("TÉCNICO ORÇAMENTISTA DE OBRAS NA CONSTRUÇÃO CIVIL")
    LstObj.AddItem ("TÉCNICO PETROQUÍMICO")
    LstObj.AddItem ("TÉCNICO QUÍMICO DE PETRÓLEO-ANALISTA DE LABORATÓRIO QUÍMICO (PETRÓLEO)")
    LstObj.AddItem ("TÉCNICO QUÍMICO EM BORRACHA")
    LstObj.AddItem ("TÉCNICO QUÍMICO EM CURTIMENTO")
    LstObj.AddItem ("TÉCNICO QUÍMICO INDUSTRIAL")
    LstObj.AddItem ("TÉCNICO QUÍMICO(PLÁSTICO)")
    LstObj.AddItem ("TÉCNICO SILVICULTOR")
    LstObj.AddItem ("TÉCNICO TÊXTIL")
    LstObj.AddItem ("TÉCNICO TÊXTIL (TRATAMENTOS QUÍMICOS)-TÉCNICO TÊXTIL (BENEFICIAMENTO)")
    LstObj.AddItem ("TÉCNICO TÊXTIL DE FIAÇÃO-TÉCNICO DE FIAÇÃO")
    LstObj.AddItem ("TÉCNICO TÊXTIL DE MALHARIA")
    LstObj.AddItem ("TÉCNICO TÊXTIL DE TECELAGEM")
    LstObj.AddItem ("ULTRASONOGRAFISTA")
    LstObj.AddItem ("URBANISTA")
    LstObj.AddItem ("UROLOGISTA")
    LstObj.AddItem ("VACINADOR")
    LstObj.AddItem ("VAGALUME")
    LstObj.AddItem ("VALETEIRO EXCLUSIVE NA AGROPECUÁRIA")
    LstObj.AddItem ("VAQUEADOR DE COUROS E PELES")
    LstObj.AddItem ("VAQUEIRO (BUBALINOS)")
    LstObj.AddItem ("VAQUEIRO INSEMINADOR")
    LstObj.AddItem ("VAQUEIRO INSEMINADOR (BOVINOS CORTE)")
    LstObj.AddItem ("VARANDEIRA")
    LstObj.AddItem ("VARREDOR DE RUAS-GARI")
    LstObj.AddItem ("VARREDOR NA CONSERVAÇÃO DE VIAS PERMANENTES (EXCETO TRILHOS)")
    LstObj.AddItem ("VASSOUREIRO-CONFECCIONADOR DE VASSOURAS DE PIAÇABA, PALHA, CERDAS PLÁSTICAS")
    LstObj.AddItem ("VAZADOR DE VIDRO FUNDIDO EM MOLDES")
    LstObj.AddItem ("VEDETE")
    LstObj.AddItem ("VENDEDOR DE CACHORRO QUENTE")
    LstObj.AddItem ("VENDEDOR DE INFORMAÇÕES COMERCIAIS-AGENTE DE VENDAS DE SERVIÇOS")
    LstObj.AddItem ("VENDEDOR DE JORNAIS E REVISTAS-JORNALEIRO (EM BANCA DE JORNAL)")
    LstObj.AddItem ("VENDEDOR DE PIPOCAS AMBULANTE-PIPOQUEIRO AMBULANTE")
    LstObj.AddItem ("VENDEDOR DE POULE")
    LstObj.AddItem ("VENDEDOR EM COMÉRCIO ATACADISTA")
    LstObj.AddItem ("VENDEDOR INTERNO")
    LstObj.AddItem ("VENDEDOR PERMISSIONÁRIO-CAMELÔ (PERMISSIONÁRIO EM PONTO FIXO)")
    LstObj.AddItem ("VENDEDOR PORTA A PORTA")
    LstObj.AddItem ("VENDEDOR PRACISTA")
    LstObj.AddItem ("VENTRÍLOQUO")
    LstObj.AddItem ("VEREADOR")
    LstObj.AddItem ("VETERINÁRIO")
    LstObj.AddItem ("VIBRADORISTA-OPERADOR DE VIBRADOR DE CONCRETO")
    LstObj.AddItem ("VICE-ALMIRANTE")
    LstObj.AddItem ("VICE-PREFEITO")
    LstObj.AddItem ("VICE-GOVERNADOR DE ESTADO")
    LstObj.AddItem ("VICE-GOVERNADOR DO DISTRITO FEDERAL")
    LstObj.AddItem ("VICE-PRESIDENTE DA REPÚBLICA")
    LstObj.AddItem ("VICE-PRESIDENTE DE MARKETING")
    LstObj.AddItem ("VICE-PRESIDENTE DE VENDAS")
    LstObj.AddItem ("VICE-DIRETOR DE CENTRO DE ENSINO FUNDAMENTAL PÚBLICO")
    LstObj.AddItem ("VIDENTE")
    LstObj.AddItem ("VIDRACEIRO (COMÉRCIO VAREJISTA)")
    LstObj.AddItem ("VIDRACEIRO COLOCADOR DE VIDROS")
    LstObj.AddItem ("VIDRACEIRO DE CLARABÓIAS-VIDRACEIRO (EDIFICAÇÕES)")
    LstObj.AddItem ("VIDREIRO")
    LstObj.AddItem ("VIGIA DA PROA-PROEIRO")
    LstObj.AddItem ("VIGIA FLORESTAL-GUARDA-RURAL")
    LstObj.AddItem ("VIGIA NOTURNO")
    LstObj.AddItem ("VIGIA PORTUÁRIO")
    LstObj.AddItem ("VIGILANTE BANCÁRIO")
    LstObj.AddItem ("VIGILANTE DE AEROPORTO-AGENTE DE PROTEÇÃO DE AEROPORTO")
    LstObj.AddItem ("VIMEIRO")
    LstObj.AddItem ("VINAGREIRO-MISTURADOR DE VINAGRE")
    LstObj.AddItem ("VINHATEIRO")
    LstObj.AddItem ("VIRADOR DE CALÇADOS")
    LstObj.AddItem ("VIRADOR DE CHAPAS")
    LstObj.AddItem ("VIRADOR EM MATADOURO")
    LstObj.AddItem ("VISITADOR DE SAÚDE EM DOMICÍLIO")
    LstObj.AddItem ("VISITADOR SANITÁRIO-AUXILIAR DE SANITARISTA")
    LstObj.AddItem ("VISTORIADOR DE RISCO DE AUTO")
    LstObj.AddItem ("VISTORIADOR DE SINISTROS")
    LstObj.AddItem ("VISTORIADOR NAVAL")
    LstObj.AddItem ("VISUAL MERCHANDISER")
    LstObj.AddItem ("VITICULTOR")
    LstObj.AddItem ("VITRALISTA (VITRAIS)")
    LstObj.AddItem ("VITRIFICADOR")
    LstObj.AddItem ("VITRINISTA-DESIGNER DE VITRINES")
    LstObj.AddItem ("VIVEIRISTA AGRÍCOLA")
    LstObj.AddItem ("VIVEIRISTA DE FLORES E PLANTAS ORNAMENTAIS")
    LstObj.AddItem ("VIVEIRISTA FLORESTAL-COLETOR DE SEMENTES (FLORESTA)")
    LstObj.AddItem ("VOCABULARISTA")
    LstObj.AddItem ("XAROPEIRO-NA INDÚSTRIA DE BEBIDAS")
    LstObj.AddItem ("ZAGUEIRO-JOGADOR DE FUTEBOL")
    LstObj.AddItem ("ZELADOR DE EDIFÍCIO-ZELADOR")
    LstObj.AddItem ("ZENJI (MISSIONÁRIO)")
    LstObj.AddItem ("ZINCADOR")
    LstObj.AddItem ("ZOOTECNISTA")
    LstObj.AddItem ("ZOÓLOGO")
    LstObj.AddItem (" Outras NÃO DEFINIDADA-RELACIONE")
End Function

