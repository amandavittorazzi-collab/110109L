VERSION 5.00
Begin VB.Form FrmLivSint 
   Caption         =   "Form1"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "FrmLivSint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DatMinSql As String
Dim DatMaxSql As String
Dim DatProxSql As String
Dim TipoEmpresa As String
Dim TabelaDestinatario As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    Me.Show
    '*******************************************
    TxtDatMin = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    '-------------------------------------------------------
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    '********************************************************
    '*******************************************************
    If Not (TipoOracle = "VAREJO" or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario@Matriz"
    End If
    '*******************************************************
    Me.Show
    '-------------------------------------------
    Screen.MousePointer = vbHourglass
    '-------------------------------------------
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '-------------------------------------------
    SQL = "SELECT * FROM CadEmpresa ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '-------------------------------------------
    Screen.MousePointer = 0
    '-------------------------------------------
    CmdFiltrar.Width = 2000
    CmdFiltrar.Left = 400
    CmdFiltrar.Top = 5650
    
    CmdImpOk.Width = 2000
    CmdImpOk.Left = 400
    CmdImpOk.Top = 5650
    
    CmdValidar.Width = 2000
    CmdValidar.Left = 400
    CmdValidar.Top = 5650
    
    CmdImpCancel.Width = 2000
    CmdImpCancel.Left = 9150
    CmdImpCancel.Top = 5650
    '-------------------------------------------
    CmdFiltrar.Visible = True
    CmdImpOk.Visible = False
    CmdValidar.Visible = False
    '-------------------------------------------
    Arq = "F:\Integrado\" + CaminhoOracle + "\TMP\SintegraCam.TXT"
    If ArquivExiste(Arq) Then
       Open Arq For Input As #1
       Line Input #1, WW
       TxtCaminho = WW
    Else
        TxtCaminho = "F:\Integrado\" + CaminhoOracle + "\TMP\"
    End If
    Close #1
    '-------------------------------------------
    TxtCaminho = UCase(TxtCaminho)
End Sub
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin.Text)
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMin.Text: Mascara: TxtDatMin.Text = MascRet
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax.Text)
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtDatMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMax.Text: Mascara: TxtDatMax.Text = MascRet
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub

Private Sub CmdImpOK_Click()
    Dim Cnpj As String
    '*******************************************************
    Screen.MousePointer = vbHourglass
    '*******************************************************
    Dim UF(29) As String
    UF(1) = "AC"
    UF(2) = "AL"
    UF(3) = "AP"
    UF(4) = "AM"
    UF(5) = "BA"
    UF(6) = "CE"
    UF(7) = "DF"
    UF(8) = "ES"
    UF(10) = "GO"
    UF(12) = "MA"
    UF(13) = "MT"
    UF(28) = "MS"
    UF(14) = "MG"
    UF(15) = "PA"
    UF(16) = "PB"
    UF(17) = "PR"
    UF(18) = "PE"
    UF(19) = "PI"
    UF(22) = "RJ"
    UF(20) = "RN"
    UF(21) = "RS"
    UF(23) = "RO"
    UF(24) = "RR"
    UF(25) = "SC"
    UF(26) = "SP"
    UF(27) = "SE"
    UF(29) = "TO"
    '*****************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TblWorkEmp("Empresa") + AspTip
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************
    SQL = "SELECT * FROM lIVCadEmpresa WHERE Codigo = " + AspTip + TblWorkEmp("Empresa") + AspTip
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************
    For Axa = 1 To Len(TblConsEmpresa("Ie"))
        If Mid$(TblConsEmpresa("Ie"), Axa, 1) >= "0" And Mid$(TblConsEmpresa("Ie"), Axa, 1) <= "9" Then
            Cpo = Cpo + Mid$(TblConsEmpresa("Ie"), Axa, 1)
        End If
    Next Axa
    InscEstadual = Right$("000000000000" + Cpo, 12)
    '*****************************************
    For Axa = 1 To Len(TblConsEmpresa("Cnpj"))
        If Mid$(TblConsEmpresa("Cnpj"), Axa, 1) >= "0" And Mid$(TblConsEmpresa("Cnpj"), Axa, 1) <= "9" Then
            Cpo = Cpo + Mid$(TblConsEmpresa("Cnpj"), Axa, 1)
        End If
    Next Axa
    Cnpj = Right$("00000000000000" + Cpo, 14)
    '*****************************************
    Empresa = TblWorkEmp("Empresa")
    '*****************************************
    '*****************************************
    Arq = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TXT"
    Open Arq For Output As #1
    '*****************************************
    '************ REGISTRO HEADER ************
    '*****************************************
    Print #1, "            ";                                           'Inscricao
    Print #1, "00";                                                     'Empresa
    Print #1, "00";                                                     'Tipo de Registro
    Print #1, "00000";                                                  'Identificador Sequencia
    Print #1, "01";                                                     '001/002-Identificador de Registro
    Print #1, "01";                                                     '003/004-Tipo de Documento
    Print #1, Format(Date, "YYYYMMDD");                                 '005/012-Data Geracao
    Print #1, Left(Time, 2); Mid(Time, 4, 2); Mid(Time, 7, 2);          '013/018-Hora
    Print #1, "0000";                                                   '019/022-Versao Nova Gia (Zeros)
    Print #1, "0204";                                                   '023/026-Versao Pre
    Print #1, "????"                                                    '027/030-Total de Registro CR
    '*****************************************
    '************ REGISTRO CR05 **************
    '*****************************************
    Print #1, InscEstadual;                                             'Inscricao
    Print #1, Empresa;                                                  'Empresa
    Print #1, "05";                                                     'Tipo de Registro
    Print #1, "000"; Empresa;                                           'Identificador Sequencia
    Print #1, "05";                                                     '001/002-Identificador de Registro
    Print #1, InscEstadual;                                             '003/014-Inscricao
    Print #1, Cnpj;                                                     '015/028-Cnpj
    Print #1, TblConsLivEmpresa("Cnae");                                '029/035-Cnae
    Print #1, TblConsLivEmpresa("RegTrib");                             '036/037-Regime Tributario
    Print #1, Format(TblWorkEmp("Data"), "YYYYMM");                     '038/043-Referencia AAAAMM
    If TblConsLivEmpresa("RegTrib") = "02" Then
        Print #1, Format(TblWorkEmp("Data"), "YYYYMM");                 '044/049-Referencia Inicial AAAAMM
    Else
        Print #1, "000000";                                             '044/049-Referencia Inicial AAAAMM
    End If
    Print #1, TblConsLivEmpresa("GiaTipo");                             '050/051-Regime Tributario
    Print #1, "1";                                                      '052/052-C/Movimento
    If TblConsLivEmpresa("GiaTipo") = "02" Then
        Print #1, "1";                                                  '053/053-Não Transmitida
    Else
        Print #1, "0";                                                  '053/053-Transmitida
    End If
    MascTip = "###############": MascCpo = Int(MascVal(TxtSdoCredor) * 100 + 0.5): Mascara
    Print #1, MascRet;                                                  '054/068-Saldo Credor
    MascTip = "###############": MascCpo = Int(MascVal(TxtSdoCredorST) * 100 + 0.5): Mascara
    Print #1, MascRet;                                                  '069/085-Saldo Credor ST
    Print #1, "61616918000154";                                         '084/094-Cnpj Linner
    Print #1, "0";                                                      '098/098-Origem do Arquivo
    MascTip = "###############": MascCpo = Int(MascVal(TxtPreEstimativa) * 100 + 0.5): Mascara
    Print #1, MascRet;                                                  '099/113-Icms Pre Estimativa
    Print #1, String$(32, "0");                                         '114/145-Chave Interna
    Print #1, "????";                                                   '146/149-Qtd.Reg CR10
    Print #1, "!!!!";                                                   '150/153-Qtd.Reg CR20
    Print #1, "@@@@";                                                   '154/157-Qtd.Reg CR30
    Print #1, "^^^^"                                                    '158/157-Qtd.Reg CR31
    '*****************************************
    '************ REGISTRO CR10 **************
    '*****************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Sum(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " Sum(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " Sum(ImpostoIcms) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " Sum(IsentasIcms) AS IsentasIcms," + Chr(13)
    SQL = SQL + " Sum(OutrasIcms) AS OutrasIcms," + Chr(13)
    SQL = SQL + " Sum(IcmsSt) AS IcmsSt," + Chr(13)
    SQL = SQL + " Sum(ImpostoIpi) AS ImpostoIpi" + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + UsuarioOracle + ".LivSaidaGia "
    SQL = SQL + " GROUP BY Cfop"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, InscEstadual;                                         'Inscricao
            Print #1, Empresa;                                              'Empresa
            Print #1, "10";                                                 'Tipo de Registro
            Print #1, "0"; TblCons("Cfop");                                 'Identificador Sequencia
            Print #1, "10";                                                 '001/002-Identificador de Registro
            Print #1, TblCons("Cfop");                                      '003/006-Cfop
            Print #1, "00";                                                 '007/008-Compl.Cfop
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '009/023-ValorContabil
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '024/038-BaseCalculoIcms
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '039/053-ImpostoIcms
            MascTip = "###############": MascCpo = Int(TblCons("IsentasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '054/068-IsentasIcms
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '069/083-OutrasIcms
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '084/098-ValorSTributaria
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '099/113-IcmsSt
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '114/128-ValorImpostoRetido
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIpi") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '129/143-OutrosImpostos
            Print #1, "????"                                                '144/147-Qtd.Reg CR10
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        '*****************************************
        '************ REGISTRO CR10 **************
        '*****************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " Cfop," + Chr(13)
        SQL = SQL + " Sum(ValorContabil) AS ValorContabil," + Chr(13)
        SQL = SQL + " Sum(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
        SQL = SQL + " Sum(ImpostoIcms) AS ImpostoIcms," + Chr(13)
        SQL = SQL + " Sum(IsentasIcms) AS IsentasIcms," + Chr(13)
        SQL = SQL + " Sum(OutrasIcms) AS OutrasIcms," + Chr(13)
        SQL = SQL + " Sum(IcmsSt) AS IcmsSt " + Chr(13)
        SQL = SQL + " FROM "
        SQL = SQL + UsuarioOracle + ".LivEntradaGia "
        SQL = SQL + " GROUP BY Cfop"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            While Not (TblCons.EOF)
                Print #1, InscEstadual;                                         'Inscricao
                Print #1, Empresa;                                              'Empresa
                Print #1, "10";                                                 'Tipo de Registro
                Print #1, "0"; TblCons("Cfop");                                 'Identificador Sequencia
                Print #1, "10";                                                 '001/002-Identificador de Registro
                Print #1, TblCons("Cfop");                                      '003/006-Cfop
                Print #1, "00";                                                 '007/008-Compl.Cfop
                MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
                Print #1, MascRet;                                              '009/023-ValorContabil
                MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
                Print #1, MascRet;                                              '024/038-BaseCalculoIcms
                MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100): Mascara
                Print #1, MascRet;                                              '039/053-ImpostoIcms
                MascTip = "###############": MascCpo = Int(TblCons("IsentasIcms") * 100 + 0.5): Mascara
                Print #1, MascRet;                                              '054/068-IsentasIcms
                MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
                Print #1, MascRet;                                              '069/083-OutrasIcms
                MascTip = "###############": MascCpo = "0": Mascara
                Print #1, MascRet;                                              '084/098-ValorSTributaria
                If Left(TblCons("Cfop"), 1) > "4" Then
                    MascTip = "###############": MascCpo = "0": Mascara
                Else
                    MascTip = "###############": MascCpo = Int(TblCons("IcmsSt") * 100 + 0.5): Mascara
                End If
                Print #1, MascRet;                                              '099/113-IcmsSt
                MascTip = "###############": MascCpo = "0": Mascara
                Print #1, MascRet;                                              '114/128-ValorImpostoRetido
                OutrosImpostos = Int((TblCons("ValorContabil") - TblCons("BaseCalculoIcms") - TblCons("IsentasIcms") - TblCons("OutrasIcms") - TblCons("IcmsSt")) * 100 + 0.5)
                MascTip = "###############": MascCpo = OutrosImpostos: Mascara
                Print #1, MascRet;                                              '129/143-OutrosImpostos
                Print #1, "????"                                                '144/147-Qtd.Reg CR10
                TblCons.MoveNext
            Wend
        End If
    End If
    Set TblCons = Nothing
    '*****************************************
    '************ REGISTRO CR14 **************
    '*****************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop ,UF," + Chr(13)
    SQL = SQL + " Sum(ValorContabilNc) AS ValorContabilNc," + Chr(13)
    SQL = SQL + " Sum(BaseCalculoIcmsNc) AS BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + " Sum(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " Sum(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " Sum(ImpostoIcms) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " Sum(IsentasIcms) AS IsentasIcms," + Chr(13)
    SQL = SQL + " Sum(OutrasIcms) AS OutrasIcms," + Chr(13)
    SQL = SQL + " Sum(IcmsSt) AS IcmsSt " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + UsuarioOracle + ".LivSaidaGia " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LPAD(Cfop,1) IN (" + AspTip + "2" + AspTip + "," + AspTip + "6" + AspTip + ")"
    SQL = SQL + " GROUP BY Cfop,UF "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, InscEstadual;                                         'Inscricao
            Print #1, Empresa;                                              'Empresa
            Print #1, "10";                                                 'Tipo de Registro
            Print #1, "0"; TblCons("Cfop");                                 'Identificador Sequencia
            Print #1, "14";                                                 '001/002-Identificador de Registro
            For A = 1 To 29
                If UF(A) = TblCons("Uf") Then
                    MascTip = "##": MascCpo = A: Mascara
                    Print #1, MascRet;                                      '003/004-UF
                    Exit For
                End If
            Next A
            If TblCons("ValorContabilNc") = 0 Then
               MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Else
               MascTip = "###############": MascCpo = "0": Mascara
            End If
            Print #1, MascRet;                                              '005/019-ValorContabil
            If TblCons("ValorContabilNc") = 0 Then
               MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Else
               MascTip = "###############": MascCpo = "0": Mascara
            End If
            Print #1, MascRet;                                              '020/034-BaseCalculoIcms
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabilNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '035/049-ValorContabilNc
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcmsNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '050/064-BaseCalculoIcmsNc
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100): Mascara
            Print #1, MascRet;                                              '065/079-ImpostoIcms
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '080/094-OutrasIcms
            MascTip = "###############": MascCpo = Int(TblCons("IcmsSt") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '095/109-ValorSTributaria
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '110/124-Petroleo/Energia
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '125/140-Valor Outros Impostos
            Print #1, "@";                                                  '141/141-Valor Beneficiario
            Print #1, "????"                                                '142/145-TOTAL REG
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************
    '************ REGISTRO CR14 **************
    '*****************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Cfop,UF," + Chr(13)
    SQL = SQL + " Sum(ValorContabilNc) AS ValorContabilNc," + Chr(13)
    SQL = SQL + " Sum(BaseCalculoIcmsNc) AS BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + " Sum(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + " Sum(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " Sum(ImpostoIcms) AS ImpostoIcms," + Chr(13)
    SQL = SQL + " Sum(IsentasIcms) AS IsentasIcms," + Chr(13)
    SQL = SQL + " Sum(OutrasIcms) AS OutrasIcms," + Chr(13)
    SQL = SQL + " Sum(IcmsSt) AS IcmsSt " + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + UsuarioOracle + ".LivEntradaGia "
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LPAD(Cfop,1) IN (" + AspTip + "2" + AspTip + "," + AspTip + "6" + AspTip + ")"
    SQL = SQL + " GROUP BY Cfop,UF "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, InscEstadual;                                         'Inscricao
            Print #1, Empresa;                                              'Empresa
            Print #1, "10";                                                 'Tipo de Registro
            Print #1, "0"; TblCons("Cfop");                                 'Identificador Sequencia
            Print #1, "14";                                                 '001/002-Identificador de Registro
            For A = 1 To 29
                If UF(A) = TblCons("Uf") Then
                    MascTip = "##": MascCpo = A: Mascara
                    Print #1, MascRet;                                      '003/004-UF
                    Exit For
                End If
            Next A
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabil") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '005/019-ValorContabil
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '020/034-BaseCalculoIcms
            MascTip = "###############": MascCpo = Int(TblCons("ValorContabilNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '035/049-ValorContabilNc
            MascTip = "###############": MascCpo = Int(TblCons("BaseCalculoIcmsNc") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '050/064-BaseCalculoIcmsNc
            MascTip = "###############": MascCpo = Int(TblCons("ImpostoIcms") * 100): Mascara
            Print #1, MascRet;                                              '065/079-ImpostoIcms
            MascTip = "###############": MascCpo = Int(TblCons("OutrasIcms") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '080/094-OutrasIcms
            MascTip = "###############": MascCpo = Int(TblCons("IcmsSt") * 100 + 0.5): Mascara
            Print #1, MascRet;                                              '095/109-ValorSTributaria
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '110/124-Petroleo/Energia
            MascTip = "###############": MascCpo = "0": Mascara
            Print #1, MascRet;                                              '125/140-Valor Outros Impostos
            Print #1, "@";                                                  '141/141-Valor Beneficiario
            Print #1, "????"                                                '142/145-TOTAL REG
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    GoTo 1000
    '*****************************************
    '************ REGISTRO CR18 **************
    '*****************************************
    SQL = "SELECT LivSaidaGia.UF||LivSaidaGia.Cfop AS UFC,LivSaidaGia.NumeracaoInicial AS NF,LivSaidaGia.DataEmissao AS Data , LivSaidaGia.ValorContabil AS Valor , Destinatario.CnpjCpf AS Cnpj ,Cep.Codigo AS CodMun" + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + UsuarioOracle + ".LivSaidaGia LivSaidaGia, "
    SQL = SQL + " " + TabelaDestinatario + " Destinatario ,Cep  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Destinatario.Codigo = LivSaidaGia.Destinatario"
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LivSaidaGia.UF IN ("
    SQL = SQL + AspTip + "AC" + AspTip + ","
    SQL = SQL + AspTip + "AP" + AspTip + ","
    SQL = SQL + AspTip + "AM" + AspTip + ","
    SQL = SQL + AspTip + "RO" + AspTip + ","
    SQL = SQL + AspTip + "RR" + AspTip + ")"
    SQL = SQL + " AND "
    SQL = SQL + " LPAD(LivSaidaGia.CFOP,1)= " + AspTip + "6" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, InscEstadual;                                       'Inscricao
            Print #1, Empresa;                                            'Empresa
            Print #1, "18";                                               'Tipo de Registro
            Print #1, "00000";                                            'Identificador Sequencia
            Print #1, "18";                                               '001/002-Identificador de Registro
            Print #1, TblCons("NF");                                      '003/008-NF
            Print #1, Format(TblCons("Data"), "YYYYMMDD");                '009/016-Data
            MascTip = "###############": MascCpo = Int(TblCons("Valor") * 100 + 0.5): Mascara
            Print #1, MascRet;                                            '017/033-Valor
            MascTip = "##############": MascCpo = TblCons("Cnpj"): Mascara
            Print #1, MascRet;                                            '034/047-Cnpj
            Print #1, Left(TblCons("CodMun"), 5)                          '048/053-Cod.Municipio
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************
    '************ REGISTRO CR18 **************
    '*****************************************
    SQL = "SELECT LivEntradaGia.UF||LivEntradaGia.Cfop AS UFC,LivEntradaGia.NumeracaoInicial AS NF,LivEntradaGia.DataEmissao AS Data , LivEntradaGia.ValorContabil AS Valor , Destinatario.CnpjCpf AS Cnpj ,Cep.Codigo AS CodMun" + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + UsuarioOracle + ".LivEntradaGia LivEntradaGia, "
    SQL = SQL + " " + TabelaDestinatario + " Destinatario ,Cep  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Destinatario.Codigo = LivEntradaGia.Destinatario"
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LivEntradaGia.UF IN ("
    SQL = SQL + AspTip + "AC" + AspTip + ","
    SQL = SQL + AspTip + "AP" + AspTip + ","
    SQL = SQL + AspTip + "AM" + AspTip + ","
    SQL = SQL + AspTip + "RO" + AspTip + ","
    SQL = SQL + AspTip + "RR" + AspTip + ")"
    SQL = SQL + " AND "
    SQL = SQL + " LPAD(LivEntradaGia.CFOP,1)= " + AspTip + "6" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Print #1, InscEstadual;                                       'Inscricao
            Print #1, Empresa;                                            'Empresa
            Print #1, "18";                                               'Tipo de Registro
            Print #1, "00000";                                            'Identificador Sequencia
            Print #1, "18";                                               '001/002-Identificador de Registro
            Print #1, TblCons("NF");                                      '003/008-NF
            Print #1, Format(TblCons("Data"), "YYYYMMDD");                '009/016-Data
            MascTip = "###############": MascCpo = Int(TblCons("Valor") * 100 + 0.5): Mascara
            Print #1, MascRet;                                            '017/033-Valor
            MascTip = "##############": MascCpo = TblCons("Cnpj"): Mascara
            Print #1, MascRet;                                            '034/047-Cnpj
            Print #1, Left(TblCons("CodMun"), 5)                          '048/053-Cod.Municipio
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************
    '************ REGISTRO CR20 **************
    '*****************************************
    '*****************************************
    '************ REGISTRO CR25 **************
    '*****************************************
    '*****************************************
    '************ REGISTRO CR31 **************
    '*****************************************
1000
    Close
    Screen.MousePointer = 0
'   Arq = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TXT"
'   Set Chamada = CreateObject("Wscript.Shell")
'   Chamada.Run "NotePad " + Arq, 1, 1
'   Set Chamada = Nothing
    '*****************************************
    CmdFiltrar.Visible = False
    CmdImpOk.Visible = False
    CmdValidar.Visible = True
    '*****************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdFiltrar_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '*******************************************************
    Screen.MousePointer = vbHourglass
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '*********************************************************
    SQL = "SELECT Cep FROM CadEmpresa WHERE Codigo = " + AspTip + TblWorkEmp("Empresa") + AspTip
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    SQL = "SELECT Uf FROM Cep WHERE Codigo = " + AspTip + TblCons("Cep") + AspTip
    SQLExecutar SQL
    Set TblConsCep = Comando.Execute
    UfEmpresa = TblConsCep("UF")
    Set TblConsCep = Nothing
    Set TblCons = Nothing
    '*******************************************************
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedido," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais," + Chr(13)
    SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    '*******************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + AspTip + Left(ListaEmpresaSelecionado.List(A), 2) + AspTip
    Next A
    SQL = SQL + " ) " + Chr(13)
    '*******************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Cfop >= " + AspTip + "5000" + AspTip + Chr(13)
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(VendaPedidoFiscais.Cfop,2,3) NOT IN (" + AspTip + "602" + AspTip + "," + AspTip + "949" + AspTip + "," + AspTip + "352" + AspTip + ")"
    End If
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LPAD(CadTipoMovimento.Cfop, 1) = " + AspTip + "S" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadTipoMovimento.LivrosIcms = " + AspTip + "X" + AspTip + Chr(13)
    SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '*******************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    Termometro.Value = 0
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '                    TEMPORARIOS
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '*******************************************************
    SQL = "DELETE LivSaidaTmp"
    SQLExecutar (SQL)
    Comando.Execute
    '*******************************************************
    On Error Resume Next
    SQL = "DROP TABLE " + UsuarioOracle + ".LivSaidaGia"
    SQLExecutar (SQL)
    Comando.Execute
    On Error GoTo 0
    '*******************************************************
    On Error Resume Next
    SQL = "CREATE TABLE " + UsuarioOracle + ".LivSaidaGia  AS SELECT * FROM LivSaidaTmp"
    SQLExecutar (SQL)
    Comando.Execute
    On Error GoTo 0
    '*******************************************************
    '*******************************************************
    SQL = "DELETE LivEntradaTmp"
    SQLExecutar (SQL)
    Comando.Execute
    '*******************************************************
    On Error Resume Next
    SQL = "DROP TABLE " + UsuarioOracle + ".LivEntradaGia"
    SQLExecutar (SQL)
    Comando.Execute
    On Error GoTo 0
    '*******************************************************
    On Error Resume Next
    SQL = "CREATE TABLE " + UsuarioOracle + ".LivEntradaGia  AS SELECT * FROM LivEntradaTmp"
    SQLExecutar (SQL)
    Comando.Execute
    On Error GoTo 0
    Titulo = Me.Caption
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '                      PEDIDOS
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '*******************************************************
    Me.Caption = Titulo + "   FATURAMENTO ..."
    Dim TblConsVendaPedido As Recordset
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaPedido.Registro," + Chr(13)
    SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
    SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
    SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
    SQL = SQL + " VendaPedido.Nota," + Chr(13)
    SQL = SQL + " VendaPedido.Serie," + Chr(13)
    SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
    SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Cfop," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.TipoMovimento," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Decreto," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito AS Contabil " + " ," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsBase," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Aliquota," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsIsento," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsOutras," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IcmsSt," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiBase," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiCredito," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiIsento, " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.IpiOutras, " + Chr(13)
    SQL = SQL + " Cep.UF AS UF, " + Chr(13)
    SQL = SQL + " Destinatario.IeRg AS IeRg  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedido," + Chr(13)
    SQL = SQL + " VendaPedidoFiscais," + Chr(13)
    SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    '*******************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + AspTip + Left(ListaEmpresaSelecionado.List(A), 2) + AspTip
    Next A
    SQL = SQL + " ) " + Chr(13)
    '*******************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.DataPedido BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaPedidoFiscais.Cfop >= " + AspTip + "5000" + AspTip + Chr(13)
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(VendaPedidoFiscais.Cfop,2,3) NOT IN (" + AspTip + "602" + AspTip + "," + AspTip + "949" + AspTip + "," + AspTip + "352" + AspTip + ")"
    End If
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LPAD(CadTipoMovimento.Cfop, 1) = " + AspTip + "S" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadTipoMovimento.LivrosIcms = " + AspTip + "X" + AspTip + Chr(13)
    SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
    Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
    '*******************************************************
    If Not (TblConsVendaPedido.EOF) Then
        TblConsVendaPedido.MoveFirst
        '*******************************************************
        While Not (TblConsVendaPedido.EOF)
            '*******************************************************
            Termometro.Value = Termometro.Value + 1
            '*******************************************************
            If Mid(TblConsVendaPedido("Cfop"), 2, 3) <> "929" Then
                SQL = "INSERT INTO " + UsuarioOracle + ".LivSaidaGia (" + Chr(13)
                SQL = SQL + "Registro, " + Chr(13)
                SQL = SQL + "Empresa, " + Chr(13)
                SQL = SQL + "Usuario, " + Chr(13)
                SQL = SQL + "RegFiscal, " + Chr(13)
                SQL = SQL + "DataEmissao, " + Chr(13)
                SQL = SQL + "Especie, " + Chr(13)
                SQL = SQL + "NumeracaoInicial, " + Chr(13)
                SQL = SQL + "NumeracaoFinal, " + Chr(13)
                SQL = SQL + "Serie, " + Chr(13)
                SQL = SQL + "SubSerie, " + Chr(13)
                SQL = SQL + "Destinatario, " + Chr(13)
                SQL = SQL + "TipoMovimento, " + Chr(13)
                SQL = SQL + "Decreto, " + Chr(13)
                SQL = SQL + "NaturezaDip, " + Chr(13)
                SQL = SQL + "Cfop, " + Chr(13)
                SQL = SQL + "Ciopi, " + Chr(13)
                SQL = SQL + "Referencia, " + Chr(13)
                SQL = SQL + "UF, " + Chr(13)
                SQL = SQL + "ValorContabil, " + Chr(13)
                SQL = SQL + "BaseCalculoIcms, " + Chr(13)
                SQL = SQL + "ValorContabilNC, " + Chr(13)
                SQL = SQL + "BaseCalculoIcmsNC, " + Chr(13)
                SQL = SQL + "AliquotaIcms, " + Chr(13)
                SQL = SQL + "ImpostoIcms, " + Chr(13)
                SQL = SQL + "IsentasIcms, " + Chr(13)
                SQL = SQL + "OutrasIcms, " + Chr(13)
                SQL = SQL + "IcmsST, " + Chr(13)
                SQL = SQL + "Complemento, " + Chr(13)
                SQL = SQL + "BaseCalculoIpi, " + Chr(13)
                SQL = SQL + "AliquotaIpi, " + Chr(13)
                SQL = SQL + "ImpostoIpi, " + Chr(13)
                SQL = SQL + "IsentasIpi, " + Chr(13)
                SQL = SQL + "OutrasIpi, " + Chr(13)
                SQL = SQL + "Observacao) " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + AspTip + TblConsVendaPedido("Registro") + AspTip + ", " + Chr(13)                   'Registro
                SQL = SQL + AspTip + TblWorkEmp("Empresa") + AspTip + ", " + Chr(13)                            'Empresa
                SQL = SQL + AspTip + TblConsVendaPedido("UsuarioCadastro") + AspTip + ", " + Chr(13)            'Usuario
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("RegFiscal")) + AspTip + ", " + Chr(13)         'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                                         'DataEmissao
                SQL = SQL + AspTip + "NF" + AspTip + ", " + Chr(13)                                             'Especie
                SQL = SQL + AspTip + TblConsVendaPedido("Nota") + AspTip + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + AspTip + TblConsVendaPedido("Nota") + AspTip + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                    SQL = SQL + AspTip + TblConsVendaPedido("Serie") + AspTip + ", " + Chr(13)                  'Serie
                Else
                    SQL = SQL + AspTip + "1" + AspTip + ", " + Chr(13)                                          'Serie
                End If
                SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                             'SubSerie
                SQL = SQL + AspTip + TblConsVendaPedido("Destinatario") + AspTip + ", " + Chr(13)               'Destinatario
                SQL = SQL + AspTip + TblConsVendaPedido("TipoMovimento") + AspTip + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + AspTip + TblConsVendaPedido("Decreto") + AspTip + ", " + Chr(13)                    'Decreto
                SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                             'NaturezaDip
                SQL = SQL + AspTip + TblConsVendaPedido("Cfop") + AspTip + ", " + Chr(13)                       'Cfop
                SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                             'Ciopi
                SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                             'Referencia
                SQL = SQL + AspTip + TblConsVendaPedido("UF") + AspTip + ", " + Chr(13)                         'UF
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("Contabil")) + AspTip + ", " + Chr(13)          'ValorContabil
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("IcmsBase")) + AspTip + ", " + Chr(13)          'BaseCalculoIcms
                If TblConsVendaPedido("IeRg") = "ISENTO" Then
                    SQL = SQL + AspTip + MascStr(TblConsVendaPedido("Contabil")) + AspTip + ", " + Chr(13)      'ValorContabilNC
                    SQL = SQL + AspTip + MascStr(TblConsVendaPedido("IcmsBase")) + AspTip + ", " + Chr(13)      'BaseCalculoIcmsNC
                Else
                    SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                          'ValorContabilNC
                    SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                          'BaseCalculoIcmsNC
                End If
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("Aliquota")) + AspTip + ", " + Chr(13)          'AliquotaIcms
                Imposto = MascVal(TblConsVendaPedido("IcmsBase")) * MascVal(TblConsVendaPedido("Aliquota")) / 100
                Imposto = Int(Imposto * 100 + 0.5) / 100
                SQL = SQL + AspTip + MascStr(Imposto) + AspTip + ", " + Chr(13)                                 'ImpostoIcms
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("IcmsIsento")) + AspTip + ", " + Chr(13)        'IsentasIcms
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("IcmsOutras")) + AspTip + ", " + Chr(13)        'OutrasIcms
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("IcmsSt")) + AspTip + ", " + Chr(13)            'IcmsST
                Complemento = 0: If TipoEmpresa = "C" Then Complemento = MascVal(TblConsVendaPedido("IpiCredito"))
                SQL = SQL + AspTip + MascStr(Complemento) + AspTip + ", " + Chr(13)                             'Complemento
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("IpiBase")) + AspTip + ", " + Chr(13)           'BaseCalculoIpi
                If TblConsVendaPedido("IpiBase") <> 0 Then
                    AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                Else
                    AliquotaIpi = 0
                End If
                SQL = SQL + AspTip + MascStr(AliquotaIpi) + AspTip + ", " + Chr(13)                             'AliquotaIpi
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("IpiCredito")) + AspTip + ", " + Chr(13)        'ImpostoIpi
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("IpiIsento")) + AspTip + ", " + Chr(13)         'IsentasIpi
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("IpiOutras")) + AspTip + ", " + Chr(13)         'OutrasIpi
                SQL = SQL + AspTip + "0" + AspTip + ") "                                                        'Observacao
                SQLExecutar (SQL)
                Comando.Execute
            Else
                SQL = "INSERT INTO " + UsuarioOracle + ".LivSaidaGia (" + Chr(13)
                SQL = SQL + "Registro, " + Chr(13)
                SQL = SQL + "Empresa, " + Chr(13)
                SQL = SQL + "Usuario, " + Chr(13)
                SQL = SQL + "RegFiscal, " + Chr(13)
                SQL = SQL + "DataEmissao, " + Chr(13)
                SQL = SQL + "Especie, " + Chr(13)
                SQL = SQL + "NumeracaoInicial, " + Chr(13)
                SQL = SQL + "NumeracaoFinal, " + Chr(13)
                SQL = SQL + "Serie, " + Chr(13)
                SQL = SQL + "SubSerie, " + Chr(13)
                SQL = SQL + "Destinatario, " + Chr(13)
                SQL = SQL + "TipoMovimento, " + Chr(13)
                SQL = SQL + "Decreto, " + Chr(13)
                SQL = SQL + "NaturezaDip, " + Chr(13)
                SQL = SQL + "Cfop, " + Chr(13)
                SQL = SQL + "Ciopi, " + Chr(13)
                SQL = SQL + "Referencia, " + Chr(13)
                SQL = SQL + "UF, " + Chr(13)
                SQL = SQL + "ValorContabil, " + Chr(13)
                SQL = SQL + "BaseCalculoIcms, " + Chr(13)
                SQL = SQL + "ValorContabilNc, " + Chr(13)
                SQL = SQL + "BaseCalculoIcmsNc, " + Chr(13)
                SQL = SQL + "AliquotaIcms, " + Chr(13)
                SQL = SQL + "ImpostoIcms, " + Chr(13)
                SQL = SQL + "IsentasIcms, " + Chr(13)
                SQL = SQL + "OutrasIcms, " + Chr(13)
                SQL = SQL + "IcmsST, " + Chr(13)
                SQL = SQL + "Complemento, " + Chr(13)
                SQL = SQL + "BaseCalculoIpi, " + Chr(13)
                SQL = SQL + "AliquotaIpi, " + Chr(13)
                SQL = SQL + "ImpostoIpi, " + Chr(13)
                SQL = SQL + "IsentasIpi, " + Chr(13)
                SQL = SQL + "OutrasIpi, " + Chr(13)
                SQL = SQL + "Observacao) " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + AspTip + TblConsVendaPedido("Registro") + AspTip + ", " + Chr(13)                   'Registro
                SQL = SQL + AspTip + TblWorkEmp("Empresa") + AspTip + ", " + Chr(13)                            'Empresa
                SQL = SQL + AspTip + TblConsVendaPedido("UsuarioCadastro") + AspTip + ", " + Chr(13)            'Usuario
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("RegFiscal")) + AspTip + ", " + Chr(13)         'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                                         'DataEmissao
                SQL = SQL + AspTip + "NF" + AspTip + ", " + Chr(13)                                             'Especie
                SQL = SQL + AspTip + TblConsVendaPedido("Nota") + AspTip + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + AspTip + TblConsVendaPedido("Nota") + AspTip + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                    SQL = SQL + AspTip + TblConsVendaPedido("Serie") + AspTip + ", " + Chr(13)                  'Serie
                Else
                    SQL = SQL + AspTip + "1" + AspTip + ", " + Chr(13)                                          'Serie
                End If
                SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                             'SubSerie
                SQL = SQL + AspTip + TblConsVendaPedido("Destinatario") + AspTip + ", " + Chr(13)               'Destinatario
                SQL = SQL + AspTip + TblConsVendaPedido("TipoMovimento") + AspTip + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + AspTip + TblConsVendaPedido("Decreto") + AspTip + ", " + Chr(13)                    'Decreto
                SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                             'NaturezaDip
                SQL = SQL + AspTip + Left(TblConsVendaPedido("Cfop"), 1) + "929" + AspTip + ", " + Chr(13)      'Cfop
                SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                             'Ciopi
                SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                             'Referencia
                SQL = SQL + AspTip + TblConsVendaPedido("UF") + AspTip + ", " + Chr(13)                         'UF
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("Contabil")) + AspTip + ", " + Chr(13)          'ValorContabil
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'BaseCalculoIcms
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("Contabil")) + AspTip + ", " + Chr(13)          'ValorContabilNC
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'BaseCalculoIcmsNC
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'AliquotaIcms
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'ImpostoIcms
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'IsentasIcms
                SQL = SQL + AspTip + MascStr(TblConsVendaPedido("Contabil")) + AspTip + ", " + Chr(13)          'OutrasIcms
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'IcmsST
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'Complemento
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'BaseCalculoIpi
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'AliquotaIpi
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'ImpostoIpi
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'IsentasIpi
                SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                              'OutrasIpi
                SQL = SQL + AspTip + "0" + AspTip + ") "                                                        'Observacao
                SQLExecutar (SQL)
                Comando.Execute
            End If
            Set TblConsVendaPedidoFiscais = Nothing
            TblConsVendaPedido.MoveNext
        Wend
    End If
    Set TblConsVendaPedido = Nothing
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '                      ECFS
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '*******************************************************
    Me.Caption = Titulo + "   ECFS ..."
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + AspTip + Left(ListaEmpresaSelecionado.List(A), 2) + AspTip
    Next A
    SQL = SQL + " ) " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcfFiscais)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '*******************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    '*******************************************************
    Set TblCons = Nothing
    '*******************************************************
    SQL = " SELECT *  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + AspTip + Left(ListaEmpresaSelecionado.List(A), 2) + AspTip
    Next A
    SQL = SQL + " ) " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data BETWEEN " + DatMinSql + " AND " + DatMaxSql
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcfFiscais)"
    SQL = SQL + " ORDER BY Data, Registro " + Chr(13)
    Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
    '*******************************************************
    If Not (TblConsVendaEcf.EOF) Then
        TblConsVendaEcf.MoveFirst
        '*******************************************************
        While Not (TblConsVendaEcf.EOF)
            '*******************************************************
            Termometro.Value = Termometro.Value + 1
            '*******************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " Aliquota , " + Chr(13)
            SQL = SQL + " IcmsBase + IcmsIsento + IcmsOutras  + IpiCredito AS Contabil " + " ," + Chr(13)
            SQL = SQL + " IcmsBase , " + Chr(13)
            SQL = SQL + " IcmsSt , " + Chr(13)
            SQL = SQL + " IcmsIsento , " + Chr(13)
            SQL = SQL + " IcmsOutras , " + Chr(13)
            SQL = SQL + " IpiBase , " + Chr(13)
            SQL = SQL + " IpiIsento , " + Chr(13)
            SQL = SQL + " IpiOutras , " + Chr(13)
            SQL = SQL + " IpiCredito , " + Chr(13)
            SQL = SQL + " TipoMovimento , " + Chr(13)
            SQL = SQL + " Decreto , " + Chr(13)
            SQL = SQL + " Cfop   " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcfFiscais " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Registro = " + AspTip + TblConsVendaEcf("Registro") + AspTip + Chr(13)
            Set TblConsVendaEcfFiscais = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVendaEcfFiscais.EOF) Then
                TblConsVendaEcfFiscais.MoveFirst
                While Not (TblConsVendaEcfFiscais.EOF)
                    If Val(TblConsVendaEcfFiscais("Cfop")) >= 5000 Then
                        '*******************************************************
                        SQL = " SELECT Cfop ,LivrosIcms , LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + AspTip + TblConsVendaEcfFiscais("TipoMovimento") + AspTip
                        Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                        Ok = True
                        If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                        If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                            If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                        End If
                        If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                        '*******************************************************
                        If Ok = True Then
                            SQL = "INSERT INTO " + UsuarioOracle + ".LivSaidaGia (" + Chr(13)
                            SQL = SQL + "Registro, " + Chr(13)
                            SQL = SQL + "Empresa, " + Chr(13)
                            SQL = SQL + "Usuario, " + Chr(13)
                            SQL = SQL + "RegFiscal, " + Chr(13)
                            SQL = SQL + "DataEmissao, " + Chr(13)
                            SQL = SQL + "Especie, " + Chr(13)
                            SQL = SQL + "NumeracaoInicial, " + Chr(13)
                            SQL = SQL + "NumeracaoFinal, " + Chr(13)
                            SQL = SQL + "Serie, " + Chr(13)
                            SQL = SQL + "SubSerie, " + Chr(13)
                            SQL = SQL + "Destinatario, " + Chr(13)
                            SQL = SQL + "TipoMovimento, " + Chr(13)
                            SQL = SQL + "Decreto, " + Chr(13)
                            SQL = SQL + "NaturezaDip, " + Chr(13)
                            SQL = SQL + "Cfop, " + Chr(13)
                            SQL = SQL + "Ciopi, " + Chr(13)
                            SQL = SQL + "Referencia, " + Chr(13)
                            SQL = SQL + "UF, " + Chr(13)
                            SQL = SQL + "ValorContabil, " + Chr(13)
                            SQL = SQL + "BaseCalculoIcms, " + Chr(13)
                            SQL = SQL + "ValorContabilNC, " + Chr(13)
                            SQL = SQL + "BaseCalculoIcmsNC, " + Chr(13)
                            SQL = SQL + "AliquotaIcms, " + Chr(13)
                            SQL = SQL + "ImpostoIcms, " + Chr(13)
                            SQL = SQL + "IsentasIcms, " + Chr(13)
                            SQL = SQL + "OutrasIcms, " + Chr(13)
                            SQL = SQL + "IcmsST, " + Chr(13)
                            SQL = SQL + "Complemento, " + Chr(13)
                            SQL = SQL + "BaseCalculoIpi, " + Chr(13)
                            SQL = SQL + "AliquotaIpi, " + Chr(13)
                            SQL = SQL + "ImpostoIpi, " + Chr(13)
                            SQL = SQL + "IsentasIpi, " + Chr(13)
                            SQL = SQL + "OutrasIpi, " + Chr(13)
                            SQL = SQL + "Observacao) " + Chr(13)
                            SQL = SQL + "VALUES ( " + Chr(13)
                            SQL = SQL + AspTip + TblConsVendaEcf("Registro") + AspTip + ", " + Chr(13)                   'Registro
                            SQL = SQL + AspTip + TblWorkEmp("Empresa") + AspTip + ", " + Chr(13)                         'Empresa
                            SQL = SQL + AspTip + TblConsVendaEcf("UsuarioCadastro") + AspTip + ", " + Chr(13)            'Usuario
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcf("RegFiscal")) + AspTip + ", " + Chr(13)         'RegFiscal
                            MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                            SQL = SQL + MascRetSql + ", " + Chr(13)                                                      'DataEmissao
                            SQL = SQL + AspTip + "MR" + AspTip + ", " + Chr(13)                                          'Especie
                            SQL = SQL + AspTip + TblConsVendaEcf("Inicial") + AspTip + ", " + Chr(13)                    'NumeracaoInicial
                            SQL = SQL + AspTip + TblConsVendaEcf("Final") + AspTip + ", " + Chr(13)                      'NumeracaoFinal
                            SQL = SQL + AspTip + TblConsVendaEcf("Ecf") + AspTip + ", " + Chr(13)                        'Serie
                            SQL = SQL + AspTip + TblConsVendaEcf("Ecf") + AspTip + ", " + Chr(13)                        'SubSerie
                            SQL = SQL + AspTip + Destinatario + AspTip + ", " + Chr(13)                                  'Destinatario
                            SQL = SQL + AspTip + TblConsVendaEcfFiscais("TipoMovimento") + AspTip + ", " + Chr(13)       'TipoMovimento
                            SQL = SQL + AspTip + TblConsVendaEcfFiscais("Decreto") + AspTip + ", " + Chr(13)             'Decreto
                            SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                          'NaturezaDip
                            SQL = SQL + AspTip + TblConsVendaEcfFiscais("Cfop") + AspTip + ", " + Chr(13)                'Cfop
                            SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                          'Ciopi
                            Ref = ""
                            If CaminhoCLiente = "SAVEG" Then
                                If TblConsVendaEcfFiscais("Aliquota") = 18 Then Ref = "A - 18"
                                If TblConsVendaEcfFiscais("Aliquota") = 7 Then Ref = "B -  7"
                                If TblConsVendaEcfFiscais("Aliquota") = 12 Then Ref = "C - 12"
                                If TblConsVendaEcfFiscais("Aliquota") = 25 Then Ref = "D - 25"
                                If TblConsVendaEcfFiscais("IcmsIsento") <> 0 Then Ref = "E - IS"
                                If TblConsVendaEcfFiscais("IcmsSt") <> 0 Then Ref = "F - ST"
                                If TblConsVendaEcfFiscais("Decreto") = 0 Then Ref = "G - CANC"
                            End If
                            SQL = SQL + AspTip + Ref + AspTip + ", " + Chr(13)                                           'Referencia
                            SQL = SQL + AspTip + UfEmpresa + AspTip + ", " + Chr(13)                                            'UF
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("Contabil")) + AspTip + ", " + Chr(13)   'ValorContabil
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("IcmsBase")) + AspTip + ", " + Chr(13)   'BaseCalculoIcms
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("Contabil")) + AspTip + ", " + Chr(13)   'ValorContabilNC
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("IcmsBase")) + AspTip + ", " + Chr(13)   'BaseCalculoIcmsNC
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("Aliquota")) + AspTip + ", " + Chr(13)   'AliquotaIcms
                            Imposto = MascVal(TblConsVendaEcfFiscais("IcmsBase")) * MascVal(TblConsVendaEcfFiscais("Aliquota")) / 100
                            Imposto = Int(Imposto * 100 + 0.5) / 100
                            SQL = SQL + AspTip + MascStr(Imposto) + AspTip + ", " + Chr(13)                                 'ImpostoIcms
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("IcmsIsento")) + AspTip + ", " + Chr(13) 'IsentasIcms
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("IcmsOutras")) + AspTip + ", " + Chr(13) 'OutrasIcms
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("IcmsSt")) + AspTip + ", " + Chr(13)     'IcmsST
                            Complemento = 0: If TipoEmpresa = "C" Then Complemento = MascVal(TblConsVendaEcfFiscais("IcmsOutras"))
                            SQL = SQL + AspTip + MascStr(Complemento) + AspTip + ", " + Chr(13)                             'Complemento
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("IpiBase")) + AspTip + ", " + Chr(13)    'BaseCalculoIpi
                            If TblConsVendaEcfFiscais("IpiBase") <> 0 Then
                                AliquotaIpi = TblConsVendaEcfFiscais("IpiCredito") / TblConsVendaEcfFiscais("IpiBase") * 100
                            Else
                                AliquotaIpi = 0
                            End If
                            SQL = SQL + AspTip + MascStr(AliquotaIpi) + AspTip + ", " + Chr(13)                             'AliquotaIpi
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("IpiCredito")) + AspTip + ", " + Chr(13) 'ImpostoIpi
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("IpiIsento")) + AspTip + ", " + Chr(13)  'IsentasIpi
                            SQL = SQL + AspTip + MascStr(TblConsVendaEcfFiscais("IpiOutras")) + AspTip + ", " + Chr(13)  'OutrasIpi
                            SQL = SQL + AspTip + "0" + AspTip + ") "                                                        'Observacao
                            SQLExecutar (SQL)
                            Comando.Execute
                        End If
                    End If
                    TblConsVendaEcfFiscais.MoveNext
                Wend
            End If
            Set TblConsVendaEcfFiscais = Nothing
            TblConsVendaEcf.MoveNext
        Wend
    End If
    Set TblConsVendaEcf = Nothing
    Termometro.Value = Termometro.Max
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '                      GEMS
    '*******************************************************
    '*******************************************************
    '*******************************************************
    '*******************************************************
    Me.Caption = Titulo + "   GEMS ..."
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "     EstGems," + Chr(13)
    SQL = SQL + "     EstGemsFiscais," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "     CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    '*******************************************************
    SQL = SQL + "     EstGems.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + AspTip + Left(ListaEmpresaSelecionado.List(A), 2) + AspTip
    Next A
    SQL = SQL + " ) " + Chr(13)
    '*******************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.EmpresaEntrada IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + AspTip + Left(ListaEmpresaSelecionado.List(A), 2) + AspTip
    Next A
    SQL = SQL + " ) " + Chr(13)
    '*******************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Registro NOT IN (SELECT Registro FROM EstGemsPagar WHERE Empresa >'50'" + Chr(13)
    SQL = SQL + "                              GROUP BY Registro )" + Chr(13)
    SQL = SQL + " AND EstGems.DocumentoEspecie IN (SELECT Codigo" + Chr(13)
    SQL = SQL + "                                 FROM CobDocTipo" + Chr(13)
    SQL = SQL + "                                 WHERE  Fiscal = 'X' )" + Chr(13)
    SQL = SQL + " AND EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND EstGemsFiscais.Cfop < " + AspTip + "5000" + AspTip + Chr(13)
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(EstGemsFiscais.Cfop,2,3) NOT IN (" + AspTip + "602" + AspTip + "," + AspTip + "949" + AspTip + "," + AspTip + "352" + AspTip + ")"
    End If
    SQL = SQL + " AND LPAD(CadTipoMovimento.Cfop,1) = " + AspTip + "E" + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '*******************************************************
    Termometro.Visible = True
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    '*******************************************************
    SQL = " SELECT EstGems.REGISTRO," + Chr(13)
    SQL = SQL + "     EstGems.Empresa," + Chr(13)
    SQL = SQL + "     EstGems.PautaFiscal," + Chr(13)
    SQL = SQL + "     EstGems.BaseIcms," + Chr(13)
    SQL = SQL + "     EstGems.Icms," + Chr(13)
    SQL = SQL + "     EstGems.UsuarioCadastro," + Chr(13)
    SQL = SQL + "     EstGems.RegFiscal," + Chr(13)
    SQL = SQL + "     EstGems.Data," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoData," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEspecie," + Chr(13)
    SQL = SQL + "     EstGems.Documento," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoSerie," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     Cep.UF AS UF ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Aliquota ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBase+EstGemsFiscais.IcmsIsento+EstGemsFiscais.IcmsOutras+EstGemsFiscais.IcmsSt+EstGemsFiscais.IpiCredito AS Contabil," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsBase," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsSt," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsIsento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsOutras ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiBase ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiIsento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiOutras ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiCredito ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.TipoMovimento ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Decreto ," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Cfop" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "     EstGems," + Chr(13)
    SQL = SQL + "     EstGemsFiscais," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "     CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    '*******************************************************
    SQL = SQL + "     EstGems.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + AspTip + Left(ListaEmpresaSelecionado.List(A), 2) + AspTip
    Next A
    SQL = SQL + " ) " + Chr(13)
    '*******************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.EmpresaEntrada IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + AspTip + Left(ListaEmpresaSelecionado.List(A), 2) + AspTip
    Next A
    SQL = SQL + " ) " + Chr(13)
    '*******************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Data BETWEEN " + DatMinSql + " AND " + DatMaxSql + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "     EstGems.Registro NOT IN (SELECT Registro FROM EstGemsPagar WHERE Empresa >'50'" + Chr(13)
    SQL = SQL + "                              GROUP BY Registro )" + Chr(13)
    SQL = SQL + " AND EstGems.DocumentoEspecie IN (SELECT Codigo" + Chr(13)
    SQL = SQL + "                                 FROM CobDocTipo" + Chr(13)
    SQL = SQL + "                                 WHERE  Fiscal = 'X' )" + Chr(13)
    SQL = SQL + " AND EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND EstGemsFiscais.Cfop < " + AspTip + "5000" + AspTip + Chr(13)
    If ChkIndustria.Value = 1 Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " SUBSTR(EstGemsFiscais.Cfop,2,3) NOT IN (" + AspTip + "602" + AspTip + "," + AspTip + "949" + AspTip + "," + AspTip + "352" + AspTip + ")"
    End If
    SQL = SQL + " AND LPAD(CadTipoMovimento.Cfop,1) = " + AspTip + "E" + AspTip + Chr(13)
    SQL = SQL + " ORDER BY EstGems.Data, EstGems.Registro" + Chr(13)
    Set TblConsEstGems = AbreTabela.SqlSELECT(SQL)
    '*******************************************************
    If Not (TblConsEstGems.EOF) Then
        TblConsEstGems.MoveFirst
        '*******************************************************
        While Not (TblConsEstGems.EOF)
            '*******************************************************
            Termometro.Value = Termometro.Value + 1
            '*******************************************************
            Me.Caption = "Analisando GEMS : " + TblConsEstGems("Registro") + " ..."
            SQL = "INSERT INTO " + UsuarioOracle + ".LivEntradaGia (" + Chr(13)
            SQL = SQL + "Registro, " + Chr(13)
            SQL = SQL + "Empresa, " + Chr(13)
            SQL = SQL + "Usuario, " + Chr(13)
            SQL = SQL + "RegFiscal, " + Chr(13)
            SQL = SQL + "DataEntrada, " + Chr(13)
            SQL = SQL + "DataEmissao, " + Chr(13)
            SQL = SQL + "Especie, " + Chr(13)
            SQL = SQL + "Numeracao, " + Chr(13)
            SQL = SQL + "Serie, " + Chr(13)
            SQL = SQL + "Fornecedor, " + Chr(13)
            SQL = SQL + "TipoMovimento, " + Chr(13)
            SQL = SQL + "Decreto, " + Chr(13)
            SQL = SQL + "NaturezaDip, " + Chr(13)
            SQL = SQL + "Cfop, " + Chr(13)
            SQL = SQL + "Ciopi, " + Chr(13)
            SQL = SQL + "Referencia, " + Chr(13)
            SQL = SQL + "UF, " + Chr(13)
            SQL = SQL + "ValorContabil, " + Chr(13)
            SQL = SQL + "ValorContabilNC, " + Chr(13)
            SQL = SQL + "PautaFiscal, " + Chr(13)
            SQL = SQL + "IcmsOperacao, " + Chr(13)
            SQL = SQL + "IcmsOperacao1, " + Chr(13)
            SQL = SQL + "IcmsOperacao2, " + Chr(13)
            SQL = SQL + "IcmsOperacao3, " + Chr(13)
            SQL = SQL + "TipoTributacaoIcms, " + Chr(13)
            SQL = SQL + "BaseCalculoIcms, " + Chr(13)
            SQL = SQL + "BaseCalculoIcmsNC, " + Chr(13)
            SQL = SQL + "AliquotaIcms, " + Chr(13)
            SQL = SQL + "ImpostoIcms, " + Chr(13)
            SQL = SQL + "IsentasIcms, " + Chr(13)
            SQL = SQL + "OutrasIcms, " + Chr(13)
            SQL = SQL + "IcmsST, " + Chr(13)
            SQL = SQL + "Complemento, " + Chr(13)
            SQL = SQL + "IpiOperacao, " + Chr(13)
            SQL = SQL + "IpiOperacao1, " + Chr(13)
            SQL = SQL + "IpiOperacao2, " + Chr(13)
            SQL = SQL + "IpiOperacao3, " + Chr(13)
            SQL = SQL + "TipoTributacaoIpi, " + Chr(13)
            SQL = SQL + "BaseCalculoIpi, " + Chr(13)
            SQL = SQL + "AliquotaIpi, " + Chr(13)
            SQL = SQL + "ImpostoIpi, " + Chr(13)
            SQL = SQL + "IsentasIpi, " + Chr(13)
            SQL = SQL + "OutrasIpi, " + Chr(13)
            SQL = SQL + "Observacao) " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + AspTip + TblConsEstGems("Registro") + AspTip + ", " + Chr(13)                      'Registro
            SQL = SQL + AspTip + TblWorkEmp("Empresa") + AspTip + ", " + Chr(13)                           'Empresa
            SQL = SQL + AspTip + TblConsEstGems("UsuarioCadastro") + AspTip + ", " + Chr(13)               'Usuario
            SQL = SQL + AspTip + MascStr(TblConsEstGems("RegFiscal")) + AspTip + ", " + Chr(13)            'RegFiscal
            MascTip = "##/##/####": MascCpo = TblConsEstGems("Data"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)                                                        'DataEntrada
            MascTip = "##/##/####": MascCpo = TblConsEstGems("DocumentoData"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)                                                        'DataEmissao
            SQL = SQL + AspTip + TblConsEstGems("DocumentoEspecie") + AspTip + ", " + Chr(13)              'Especie
            SQL = SQL + AspTip + TblConsEstGems("Documento") + AspTip + ", " + Chr(13)                     'Numeracao
            If Not (IsNull(TblConsEstGems("DocumentoSerie"))) Then
                SQL = SQL + AspTip + TblConsEstGems("DocumentoSerie") + AspTip + ", " + Chr(13)            'Serie
            Else
                SQL = SQL + AspTip + "" + AspTip + ", " + Chr(13)                                          'Serie
            End If
            SQL = SQL + AspTip + TblConsEstGems("DocumentoEmitente") + AspTip + ", " + Chr(13)             'Fornecedor
            SQL = SQL + AspTip + TblConsEstGems("TipoMovimento") + AspTip + ", " + Chr(13)                 'TipoMovimento
            SQL = SQL + AspTip + TblConsEstGems("Decreto") + AspTip + ", " + Chr(13)                       'Decreto
            SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                            'NaturezaDip
            SQL = SQL + AspTip + TblConsEstGems("Cfop") + AspTip + ", " + Chr(13)                          'Cfop
            SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                            'Ciopi
            SQL = SQL + AspTip + "  " + AspTip + ", " + Chr(13)                                            'Referencia
            SQL = SQL + AspTip + TblConsEstGems("UF") + AspTip + ", " + Chr(13)                            'UF
            '*******************************************************
            If TblConsEstGems("PautaFiscal") <> 0 And TblConsEstGems("BaseIcms") <> 0 Then
                Pauta = TblConsEstGems("PautaFiscal") - TblConsEstGems("BaseIcms")
            Else
                Pauta = 0
            End If
            SQL = SQL + AspTip + MascStr(TblConsEstGems("Contabil") - Pauta) + AspTip + ", " + Chr(13)     'ValorContabil
            SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                             'ValorContabilNC
            SQL = SQL + AspTip + MascStr(TblConsEstGems("PautaFiscal")) + AspTip + ", " + Chr(13)          'PautaFiscal
            '*******************************************************
            TotOperacao = TblConsEstGems("IcmsBase") + TblConsEstGems("IcmsOutras") + TblConsEstGems("IcmsIsento")
            SQL = SQL + AspTip + MascStr(TotOperacao) + AspTip + ", " + Chr(13)                            'IcmsOperacao
            If MascVal(TblConsEstGems("IcmsOutras")) <> 0 Or TotOperacao = 0 Then
                Tip = "3"
            End If
            If MascVal(TblConsEstGems("IcmsIsento")) <> 0 Then
                Tip = "2"
            End If
            If MascVal(TblConsEstGems("IcmsBase")) <> 0 Then
                Tip = "1"
            End If
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IcmsBase") - Pauta) + AspTip + ", " + Chr(13)     'IcmsOperacao1
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IcmsIsento")) + AspTip + ", " + Chr(13)           'IcmsOperacao2
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IcmsOutras")) + AspTip + ", " + Chr(13)           'IcmsOperacao3
            SQL = SQL + AspTip + Tip + AspTip + ", " + Chr(13)                                             'TipoTributacaoIcms
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IcmsBase") - Pauta) + AspTip + ", " + Chr(13)     'BaseCalculoIcms
            SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                             'BaseCalculoIcmsNC
            SQL = SQL + AspTip + MascStr(TblConsEstGems("Aliquota")) + AspTip + ", " + Chr(13)             'AliquotaIcms
            Imposto = MascVal(TblConsEstGems("IcmsBase")) * MascVal(TblConsEstGems("Aliquota")) / 100
            Imposto = Int(Imposto * 100 + 0.5) / 100
            If Right(TblConsEstGems("Cfop"), 3) = "604" Then
                Imposto = TblConsEstGems("Icms")
            End If
            SQL = SQL + AspTip + MascStr(Imposto) + AspTip + ", " + Chr(13)                                'ImpostoIcms
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IcmsIsento")) + AspTip + ", " + Chr(13)           'IsentasIcms
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IcmsOutras")) + AspTip + ", " + Chr(13)           'OutrasIcms
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IcmsSt")) + AspTip + ", " + Chr(13)               'IcmsST
            Complemento = 0: If TipoEmpresa = "C" Then Complemento = MascVal(TblConsEstGems("IcmsOutras"))
            SQL = SQL + AspTip + MascStr(Complemento) + AspTip + ", " + Chr(13)                            'Complemento
            TotOperacao = TblConsEstGems("IpiBase") + TblConsEstGems("IpiOutras") + TblConsEstGems("IpiIsento")
            SQL = SQL + AspTip + MascStr(TotOperacao) + AspTip + ", " + Chr(13)                            'IpiOperacao
            If MascVal(TblConsEstGems("IpiOutras")) <> 0 Or TotOperacao = 0 Then
                Tip = "3"
            End If
            If MascVal(TblConsEstGems("IpiIsento")) <> 0 Then
                Tip = "2"
            End If
            If MascVal(TblConsEstGems("IpiBase")) <> 0 Then
                Tip = "1"
            End If
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IpiBase")) + AspTip + ", " + Chr(13)              'IpiOperacao1
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IpiIsento")) + AspTip + ", " + Chr(13)            'IpiOperacao2
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IpiOutras")) + AspTip + ", " + Chr(13)            'IpiOperacao3
            SQL = SQL + AspTip + Tip + AspTip + ", " + Chr(13)                                             'TipoTributacaoIpi
            SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                             'BaseCalculoIpi
            SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                             'AliquotaIpi
            SQL = SQL + AspTip + MascStr(TblConsEstGems("IpiCredito")) + AspTip + ", " + Chr(13)           'ImpostoIpi
            SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                             'IsentasIpi
            SQL = SQL + AspTip + "0" + AspTip + ", " + Chr(13)                                             'OutrasIpi
            SQL = SQL + AspTip + "0" + AspTip + ") "                                                       'Observacao
            SQLExecutar (SQL)
            Comando.Execute
            TblConsEstGems.MoveNext
        Wend
    End If
    Set TblConsEstGems = Nothing
    '********************************************************************************
    Termometro.Value = Termometro.Max
    '********************************************************************************
    Me.Caption = Titulo
    '********************************************************************************
    Termometro.Visible = False
    Screen.MousePointer = 0
    '********************************************************************************
    CmdFiltrar.Visible = False
    CmdImpOk.Visible = True
    CmdValidar.Visible = False

End Sub
Private Sub GiaSaidas()
    Screen.MousePointer = 0
    Termometro.Visible = False
End Sub
Private Sub CmdValidar_Click()
    '*******************************************************
    Screen.MousePointer = vbHourglass
    '*******************************************************
    Dim Linha As String
    ArqTxt = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TXT"
    ArqTmp = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TMP"
    ArqTem = "C:\Linner\GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".TEM"
    ArqPrf = TxtCaminho + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".PRF"
    ArqMor = TxtCaminho + "GIA" + Format(TblWorkEmp("Data"), "MMYY") + ".P" + TblWorkEmp("Empresa")
    If ArquivExiste(ArqPrf) Then Kill ArqPrf
    Set Chamada = CreateObject("Wscript.Shell")
    Sort = "F:\UTIL\SORTCOM I 1000 CR-DELIM ; S " + ArqTxt + ";O " + ArqTmp + " ;K 1,27 DES;P0;G"
    Chamada.Run Sort, 0, 1
    Set Chamada = Nothing
    Open ArqTmp For Input As #1
    Open ArqTem For Output As #2
    Reg05% = 0: Reg10% = 0: Reg14% = 0: Reg18% = 0: Reg20% = 0: Reg25% = 0: Reg31% = 0
    While Not (EOF(1))
        Line Input #1, Linha
        If Mid$(Linha, 22, 2) = "01" Then
            Linha = Left$(Linha, InStr(Linha, "????") - 1)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg05%), 2, 4), 4)
            Reg05% = 0
            Reg10% = 0
            Reg14% = 0
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
            Reg31% = 0
            Print #2, Linha
            GoTo 10000
        End If
        If Mid$(Linha, 22, 2) = "05" Then
            Reg05% = Reg05% + 1
            Linha = Left$(Linha, InStr(Linha, "????") - 1)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg10%), 2, 4), 4)
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg20%), 2, 4), 4)
            Linha = Linha + "0000"
            Linha = Linha + Right$("0000" + Mid$(Str$(Reg31%), 2, 4), 4)
            Reg10% = 0
            Reg14% = 0
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
            Reg31% = 0
        End If
        If Mid$(Linha, 22, 2) = "10" Then
            Reg10% = Reg10% + 1
            Linha = Left$(Linha, InStr(Linha, "????") - 1) + Right$("0000" + Mid$(Str$(Reg14%), 2, 4), 4)
            Reg14% = 0
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "14" Then
            Reg14% = Reg14% + 1
            If Reg18% <> 0 Then
                Linha = Left$(Linha, InStr(Linha, "@") - 1) + "1" + Right$("0000" + Mid$(Str$(Reg18%), 2, 4), 4)
            Else
                Linha = Left$(Linha, InStr(Linha, "@") - 1) + "0" + Right$("0000" + Mid$(Str$(Reg18%), 2, 4), 4)
            End If
            Reg18% = 0
            Reg20% = 0
            Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "18" Then Reg18% = Reg18% + 1
        If Mid$(Linha, 22, 2) = "20" Then
            Reg20% = Reg20% + 1
            Linha = Left$(Linha, InStr(Linha, "????") - 1) + Right$("0000" + Mid$(Str$(Reg25%), 2, 4), 4)
            Reg25% = 0
        End If
        If Mid$(Linha, 22, 2) = "25" Then Reg25% = Reg25% + 1
        If Mid$(Linha, 22, 2) = "31" Then Reg31% = Reg31% + 1
        Print #2, Linha
    Wend
10000
    Close
    '*******************************************************
    Screen.MousePointer = 0
    '*******************************************************
    Set Chamada = CreateObject("Wscript.Shell")
    Sort = "F:\UTIL\SORTCOM I 1000 CR-DELIM ; S " + ArqTem + ";O " + ArqTmp + " ;K 1,27;P0;G"
    Chamada.Run Sort, 0, 1
    Set Chamada = Nothing
    Open ArqPrf For Output As #2
    Open ArqTmp For Input As #1
    While Not (EOF(1))
        Line Input #1, Linha
        Print #2, Mid$(Linha, 22)
    Wend
    Close
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "NotePad " + ArqPrf, 1, 0
    Set Chamada = Nothing
    
    If ArquivExiste(ArqMor) Then Kill ArqMor
    FileCopy ArqPrf, ArqMor
    Kill ArqTmp
    Kill ArqTem
    '*******************************************************
    CmdFiltrar.Visible = True
    CmdImpOk.Visible = False
    CmdValidar.Visible = False
End Sub
Private Sub TxtSdoCredor_GotFocus()
    TxtSdoCredor.SelStart = 0
    TxtSdoCredor.SelLength = Len(TxtSdoCredor.Text)
    TxtSdoCredor.BackColor = &H80000016
End Sub
Private Sub TxtSdoCredor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSdoCredor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSdoCredor_LostFocus()
    TxtSdoCredor.BackColor = &H80000005
    If Len(TxtSdoCredor.Text) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSdoCredor.Text: Mascara: TxtSdoCredor.Text = MascRet
    End If
End Sub
Private Sub TxtSdoCredorST_GotFocus()
    TxtSdoCredorST.SelStart = 0
    TxtSdoCredorST.SelLength = Len(TxtSdoCredorST.Text)
    TxtSdoCredorST.BackColor = &H80000016
End Sub
Private Sub TxtSdoCredorST_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSdoCredorST_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSdoCredorST_LostFocus()
    TxtSdoCredorST.BackColor = &H80000005
    If Len(TxtSdoCredorST.Text) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSdoCredorST.Text: Mascara: TxtSdoCredorST.Text = MascRet
    End If
End Sub
Private Sub TxtPreEstimativa_GotFocus()
    TxtPreEstimativa.SelStart = 0
    TxtPreEstimativa.SelLength = Len(TxtPreEstimativa.Text)
    TxtPreEstimativa.BackColor = &H80000016
End Sub
Private Sub TxtPreEstimativa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPreEstimativa_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPreEstimativa_LostFocus()
    TxtPreEstimativa.BackColor = &H80000005
    If Len(TxtPreEstimativa.Text) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtPreEstimativa.Text: Mascara: TxtPreEstimativa.Text = MascRet
    End If
End Sub
Private Sub TxtCaminho_GotFocus()
    TxtCaminho = UCase(TxtCaminho)
    TxtCaminho.SelStart = 0
    TxtCaminho.SelLength = Len(TxtCaminho.Text)
    TxtCaminho.BackColor = &H80000016
End Sub
Private Sub TxtCaminho_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCaminho_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCaminho_LostFocus()
    TxtCaminho.BackColor = &H80000005
    Arq = "F:\Integrado\" + CaminhoOracle + "\TMP\SintegraCam.TXT"
    Open Arq For Output As #1
    Print #1, TxtCaminho
    Close #1
End Sub

