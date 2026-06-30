VERSION 5.00
Begin VB.Form FrmLivAuditorSpedFiscal 
   Caption         =   "Verificar Problemas nas Movimentações - EFD Icms"
   ClientHeight    =   6375
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11280
   Icon            =   "FrmLivAuditorSpedFiscal.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11280
   Begin VB.CommandButton CmdImpOK 
      Caption         =   "&Visualizar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   5600
      Picture         =   "FrmLivAuditorSpedFiscal.frx":2CCA
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5040
      Width           =   2685
   End
   Begin VB.CommandButton CmdSair 
      Caption         =   "&Sair"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   8280
      Picture         =   "FrmLivAuditorSpedFiscal.frx":3594
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5040
      Width           =   2685
   End
   Begin VB.Frame Frame1 
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   -120
      Width           =   11295
      Begin VB.Frame Frame2 
         Height          =   6015
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   11055
         Begin VB.CheckBox ChkTodas 
            Caption         =   "Executar Todas"
            Height          =   255
            Left            =   5520
            TabIndex        =   12
            Top             =   4500
            Value           =   1  'Checked
            Width           =   1695
         End
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   8080
            MaxLength       =   10
            TabIndex        =   9
            ToolTipText     =   "Período Inicial"
            Top             =   4440
            Width           =   1150
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   9510
            MaxLength       =   10
            TabIndex        =   8
            ToolTipText     =   "Período Final"
            Top             =   4440
            Width           =   1150
         End
         Begin VB.Frame Frame3 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1515
            Left            =   120
            TabIndex        =   4
            Top             =   4320
            Width           =   5040
            Begin VB.ListBox ListaEmpresa 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1110
               Left            =   60
               TabIndex        =   5
               Top             =   180
               Width           =   4905
            End
         End
         Begin VB.Frame FraDisp 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4185
            Left            =   55
            TabIndex        =   2
            Top             =   130
            Width           =   10900
            Begin VB.ListBox ListaFiltro 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   3840
               Left            =   90
               Sorted          =   -1  'True
               TabIndex        =   3
               Top             =   210
               Width           =   10725
            End
         End
         Begin VB.Label Label2 
            Caption         =   "a"
            Height          =   255
            Left            =   9320
            TabIndex        =   11
            Top             =   4500
            Width           =   135
         End
         Begin VB.Label Label1 
            Caption         =   "Período:"
            Height          =   255
            Left            =   7380
            TabIndex        =   10
            Top             =   4500
            Width           =   615
         End
      End
   End
End
Attribute VB_Name = "FrmLivAuditorSpedFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim EmpresaAnalisada As String
Private Sub Form_Load()
    Dim Lst As Integer
    Dim List As Integer
    ServerOk = "OK"
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11393
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 930
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(TblWorkEmp("Data"))
    TxtDataTermino = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Cnpj <> '00.000.000/0051-50'" + Chr(13)
    SQL = SQL + " AND   Codigo <> '00'" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    Lst = 0
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        If TblCons("Codigo") = TblWorkEmp("Empresa") Then List = Lst
        Lst = Lst + 1
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    ListaEmpresa.TopIndex = List
    ListaEmpresa.ListIndex = List
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    ListaFiltro.Clear
    ListaFiltro.AddItem (MLeftSt("01 Entradas, Tipo de Movimento com CFOP de Saída", 300) + "001")
    ListaFiltro.AddItem (MLeftSt("02 Entradas, Notas com CFOP de Saída", 300) + "002")
    ListaFiltro.AddItem (MLeftSt("03 Entradas, Notas de Transporte com Modelo do Documento Incoerente", 300) + "003")
    ListaFiltro.AddItem (MLeftSt("04 Entradas, Notas de Transporte, Energia e TeleComunicação sem AS Fiscais", 300) + "004")
    ListaFiltro.AddItem (MLeftSt("05 Entradas, Notas com Chave NFE Duplicada", 300) + "005")
    ListaFiltro.AddItem (MLeftSt("06 Entradas, Notas com Divergência de agrupamento CST, Aliquota e CFOP entre Itens e Fiscais", 300) + "006")
    ListaFiltro.AddItem (MLeftSt("07 Entradas, Notas de CT-e sem Chave Eletrônica", 300) + "007")
    ListaFiltro.AddItem (MLeftSt("08 Entradas, Notas de Terceiros sem Items", 300) + "008")
    ListaFiltro.AddItem (MLeftSt("09 Entradas, Notas sem AS Fiscais", 300) + "009")
    ListaFiltro.AddItem (MLeftSt("10 Entradas, Notas Divergentes Base e Valor de Icms entre Fiscais e Capa", 300) + "010")
    ListaFiltro.AddItem (MLeftSt("11 Entradas, Notas Divergentes Cálculo Base de Icms X Alíquota diferente do Icms", 300) + "011")
    ListaFiltro.AddItem (MLeftSt("12 Entradas, Notas do Simples Nacional com alíquota indevida", 300) + "012")
    ListaFiltro.AddItem (MLeftSt("13 Entradas, Nota do Ciap nao encontrada nas Gems", 300) + "013")
    ListaFiltro.AddItem (MLeftSt("14 Entradas, Nota do Ciap que não existem no Caf", 300) + "014")
    ListaFiltro.AddItem (MLeftSt("15 Entradas, Nota com Difal e Cfop incoerente", 300) + "015")
    ListaFiltro.AddItem (MLeftSt("16 Saída, Notas Divergentes Cálculo Base de Icms X Alíquota diferente do Icms", 300) + "016")
    ListaFiltro.AddItem (MLeftSt("17 Saída, Notas Divergentes Base e Valor de Icms entre Fiscais e Capa", 300) + "017")
    ListaFiltro.AddItem (MLeftSt("18 Saída, Notas sem AS Fiscais", 300) + "018")
    ListaFiltro.AddItem (MLeftSt("19 Saída, Tipo de Movimento com CFOP de Entrada", 300) + "019")
    ListaFiltro.AddItem (MLeftSt("20 Saída, Notas com CFOP de Entrada", 300) + "020")
    ListaFiltro.AddItem (MLeftSt("21 ECF, Movimento de ECFs não Cadastrada ou não Importada", 300) + "021")
   'ListaFiltro.AddItem (MLeftSt("22 ECF, Movimento com divergência entre valores da Capa e Itens", 300) + "022") 'Processo#00248268 Retirar do auditor fiscal (Sped icms) validação da query 022.
    ListaFiltro.AddItem (MLeftSt("23 ECF, Movimento com divergência entre valores dos Itens e Fiscais", 300) + "023")
    ListaFiltro.AddItem (MLeftSt("24 ECF, Movimento com divergência entre alíquotas dos Itens e Fiscais", 300) + "024")
    ListaFiltro.AddItem (MLeftSt("25 ECF, Movimento com divergência na base e/ou imposto de Icms, entre mapa resumo e detalhes", 300) + "025")
    '****************************************************************************************************************************
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub TxtDataInicio_GotFocus()
    TxtDataInicio.SelStart = 0
    TxtDataInicio.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataInicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataInicio_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataInicio_LostFocus()
    If TxtDataInicio <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataInicio: Mascara: TxtDataInicio = MascRet
    End If
End Sub
Private Sub TxtDataTermino_GotFocus()
    TxtDataTermino.SelStart = 0
    TxtDataTermino.SelLength = Len(TxtDataTermino)
End Sub
Private Sub TxtDataTermino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataTermino_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataTermino_LostFocus()
    If TxtDataTermino <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataTermino: Mascara: TxtDataTermino = MascRet
        If Right(TxtDataInicio, 7) <> Right(TxtDataTermino, 7) Then
           TxtDataInicio.SetFocus
        End If
    End If
End Sub
Private Sub CmdImpOK_Click()
    If ListaFiltro.ListIndex < 0 And Chktodas = 0 Then
       MsgBox "Selecione uma opção de Análise", vbExclamation, "Atenção !!!"
       Exit Sub
    End If
    '*********************************************************************************************
    Call VerificaInconsistencia(Right(ListaFiltro.List(ListaFiltro.ListIndex), 3), Chktodas.Value)
End Sub
Private Sub ListaEmpresa_Click()
    EmpresaAnalisada = Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)
End Sub
Private Sub VerificaInconsistencia(OpcaoVerificacao As String, Todos As Integer)
    Titulo = Me.Caption
    Me.Caption = "AGUARDE ANALISANDO... ": DoEvents
    Screen.MousePointer = vbHourglass
    Arq = PastaLinner + "FISCAL_INCONSISTENCIA.TXT"
    Open Arq For Output As #1
    '----------------------------------------------------------------------------
    Print #1, "INCONSISTÊNCIAS ENCONTRADAS. SE NÃO RETORNAR INFORMAÇÃO, FAVOR DESCONSIDERAR ARQUIVO"
    Print #1,
    'If (OpcaoVerificacao = "001" Or Todos = 1) Then
    '    '****************************************************************************
    '    'INCONSISTENCIA NO BLOCO 0205
    '    '****************************************************************************
    '    SQL = " SELECT Codigo," + Chr(13)
    '    SQL = SQL + "  Referencia, " + Chr(13)
    '    SQL = SQL + "  Nome" + Chr(13)
    '    SQL = SQL + " FROM CadProduto" + Chr(13)
    '    SQL = SQL + "  WHERE Codigo IN (SELECT SUBSTR(S1.Codigo, 9, 8) AS Codigo" + Chr(13)
    '    SQL = SQL + "                    FROM (SELECT TO_CHAR(Data, 'RRRRMMDD') || Codigo AS Codigo" + Chr(13)
    '    SQL = SQL + "                             FROM Sped0205" + Chr(13)
    '    SQL = SQL + "                       WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
    '    SQL = SQL + "                    GROUP BY TO_CHAR(Data, 'RRRRMMDD') || Codigo" + Chr(13)
    '    SQL = SQL + "                    HAVING COUNT(*) > 1) S1)" + Chr(13)
    '    SQL = SQL + "    AND ROWNUM <= 5000" + Chr(13)
    '    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '    If Not (TblCons.EOF) Then
    '        Print #1, "CADASTROS ..."
    '        Print #1,
    '        Print #1, "Produto-Linner   Produto_Superus  Nome                                                                                                                                           "
    '        Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    '        TblCons.MoveFirst
    '        While Not (TblCons.EOF)
    '            Print #1, Left(TblCons("Codigo") + Space(17), 17);
    '            Print #1, Left(TblCons("Referencia") + Space(17), 17);
    '            Print #1, Left(TblCons("Nome") + Space(100), 100)
    '            TblCons.MoveNext
    '        Wend
    '        Print #1,
    '        Print #1, "OCORRÊNCIA: PARA O(S) PRODUTO(S) ACIMA OCORRERÁ DUPLICIDADE DE CHAVE NO BLOCO 0205, CADASTROS -> SPED PIS COFINS (CONTRIBUIÇÕES) -> EXCLUSÃO DE REGISTROS DUPLICADOS NO SPED0205."
    '        Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    '        Print #1,
    '    End If
    '    Set TblCons = Nothing
    'End If
    If (OpcaoVerificacao = "001" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADAS COM TIPO DE MOVIMENTO DE SAIDA
        '****************************************************************************
        SQL = " SELECT Est.Registro," + Chr(13)
        SQL = SQL + "  Est.Empresa," + Chr(13)
        SQL = SQL + "  Est.Data," + Chr(13)
        SQL = SQL + "  Est.Documento AS Nota," + Chr(13)
        SQL = SQL + "  Est.DocumentoEmitente AS Emitente," + Chr(13)
        SQL = SQL + "  Cad.Codigo AS TipoMovimento," + Chr(13)
        SQL = SQL + "  Cad.Nome AS DescTipoMov," + Chr(13)
        SQL = SQL + "  Cad.Cfop AS CfopTipoMov" + Chr(13)
        SQL = SQL + " FROM EstGems          Est," + Chr(13)
        SQL = SQL + "      CadTipoMovimento Cad" + Chr(13)
        SQL = SQL + " WHERE Est.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND Est.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND Cad.Codigo = Est.Tipomovimento" + Chr(13)
        SQL = SQL + "   AND Est.Tipogems IN ('1','2')" + Chr(13)
        SQL = SQL + "   AND Cad.LivrosIcms = 'X'" + Chr(13)
        SQL = SQL + "   AND NOT Cad.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 5000" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       Emitente   TipoMovimento   Descrição TipoMovimento          CFOP TipoMovimento   "
            Print #1, "-------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Emitente") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(TblCons("DescTipoMov") + Space(33), 33);
                Print #1, Left(TblCons("CfopTipoMov") + Space(20), 20)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) NOTA(S) ACIMA IRÃO PARA O SPED FISCAL! SÓ QUE PARA O LIVRO DE ENTRADA A(S) MESMA(S) NÃO SAIRA(ÃO)!"
            Print #1, "É NECESSARIO REVISAR O CFOP VINCULADO AO TIPO DE MOVIMENTO OU CRIAR UM TIPO NOVO PARA CORREÇÃO DO PROBLEMA.        "
            Print #1, "-------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "002" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADAS COM CFOP DE SAIDA
        '****************************************************************************
        SQL = " SELECT Est.Registro," + Chr(13)
        SQL = SQL + "  Est.Empresa," + Chr(13)
        SQL = SQL + "  Est.Data," + Chr(13)
        SQL = SQL + "  Est.Documento," + Chr(13)
        SQL = SQL + "  TO_NUMBER(SUBSTR(Est.RegFiscal, 3, 9)) AS Chave," + Chr(13)
        SQL = SQL + "  Est.TipoMovimento," + Chr(13)
        SQL = SQL + "  Est.ValorTotal," + Chr(13)
        SQL = SQL + "  Fis.Cfop" + Chr(13)
        SQL = SQL + " FROM EstGems        Est," + Chr(13)
        SQL = SQL + "      EstGemsFiscais Fis" + Chr(13)
        SQL = SQL + " WHERE Est.Registro = Fis.Registro" + Chr(13)
        SQL = SQL + "   AND Est.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND Est.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND Est.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND Fis.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "   AND Fis.Cfop BETWEEN '5000' AND '8000'" + Chr(13)
        SQL = SQL + "   AND Est.TipoMovimento IN" + Chr(13)
        SQL = SQL + "           (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 5000" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Chave Integração   Nota       TipoMovimento   ValorTotal               "
            Print #1, "----------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(CStr(TblCons("Chave")) + Space(19), 19);
                Print #1, Left(TblCons("Documento") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(Trim(PFormat(TblCons("ValorTotal"), "99999999#,##")) + Space(14), 14)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) DE ENTRADA ACIMA, EXISTE CFOP DE SAÍDA NAS FISCAIS VERIFIQUE !!!"
            Print #1, "----------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "003" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADAS COM DOC. ESPECIE INCORRETO APARTIR DO TIPO DE MOVIMENTO
        '****************************************************************************
        SQL = " SELECT Est.Registro," + Chr(13)
        SQL = SQL + "  Est.Empresa," + Chr(13)
        SQL = SQL + "  Est.Data," + Chr(13)
        SQL = SQL + "  Est.Documento," + Chr(13)
        SQL = SQL + "  Est.TipoMovimento," + Chr(13)
        SQL = SQL + "  Cad.Nome," + Chr(13)
        SQL = SQL + "  Cad.Transporte" + Chr(13)
        SQL = SQL + " FROM Estgems           Est," + Chr(13)
        SQL = SQL + "      CadTipoMovimento  Cad" + Chr(13)
        SQL = SQL + " WHERE Est.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND Est.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND Est.TipoMovimento = Cad.Codigo" + Chr(13)
        SQL = SQL + "   AND Est.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND Est.Registro in (SELECT Registro FROM EstGemsFiscais)" + Chr(13)
        SQL = SQL + "   AND Est.DocumentoEspecie IN ('FE', 'NF')" + Chr(13)
        SQL = SQL + "   AND Est.TipoMovimento IN" + Chr(13)
        SQL = SQL + "              (SELECT Codigo FROM CadTipoMovimento WHERE Transporte = 'X')" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 5000" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       TipoMovimento   Descrição TipoMovimento          Transporte "
            Print #1, "------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Documento") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(TblCons("Nome") + Space(33), 33);
                Print #1, Left(TblCons("Transporte") + Space(11), 11)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA CONSTA MODELO DO DOCUMENTO 55 OU 01 E A FLAG TRANSPORTE DO TIPO DE MOVIMENTO ESTA MARCADO É NECESSARIO CORREÇÃO!!!"
            Print #1, "------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "004" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADAS TRANSPORTE, ENERGIA E TELECOMUNICAÇÃO SEM FISCAIS
        '****************************************************************************
        SQL = " SELECT Est.Registro," + Chr(13)
        SQL = SQL + "  Est.Documento," + Chr(13)
        SQL = SQL + "  Est.Empresa," + Chr(13)
        SQL = SQL + "  Est.Data," + Chr(13)
        SQL = SQL + "  Est.Cfop," + Chr(13)
        SQL = SQL + "  Est.ValorTotal," + Chr(13)
        SQL = SQL + "  Cad.Codigo AS TipoMovimento," + Chr(13)
        SQL = SQL + "  Cad.Nome" + Chr(13)
        SQL = SQL + " FROM EstGems          Est," + Chr(13)
        SQL = SQL + "      CadTipomovimento Cad" + Chr(13)
        SQL = SQL + " WHERE Est.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND Est.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND Est.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND Est.TipoMovimento = Cad.Codigo" + Chr(13)
        SQL = SQL + "   AND Cad.LivrosIcms = 'X'" + Chr(13)
        SQL = SQL + "   AND (Cad.EnergiaEletrica = 'X' OR Cad.TeleComunicacao = 'X' OR" + Chr(13)
        SQL = SQL + "        Cad.Transporte = 'X')" + Chr(13)
        SQL = SQL + "   AND Est.Registro NOT IN (SELECT Registro FROM EstgemsFiscais)" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       CFOP   Valor Total   TipoMovimento   Descrição TipoMovimento                               "
            Print #1, "-----------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Documento") + Space(11), 11);
                Print #1, Left(TblCons("Cfop") + Space(7), 7);
                Print #1, Left(Trim(PFormat(TblCons("ValorTotal"), "99999999#,##")) + Space(14), 14);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(TblCons("Nome") + Space(33), 33)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA (ENERGIA, TRANSPORTE OU TELECOMUNICAÇÃO) NÃO EXISTE AS FISCAIS, É NECESSARIO CORREÇÃO !!!"
            Print #1, "-----------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "005" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADAS PARA NOTAS DIFERENTES PARA UMA MESMA CHAVENFE
        '****************************************************************************
        SQL = " SELECT Est.Registro," + Chr(13)
        SQL = SQL + " Est.Documento," + Chr(13)
        SQL = SQL + " Est.Data," + Chr(13)
        SQL = SQL + " Est.Empresa," + Chr(13)
        SQL = SQL + " Est.TipoMovimento," + Chr(13)
        SQL = SQL + " Est.ChaveNfe" + Chr(13)
        SQL = SQL + "   FROM (SELECT ChaveNfe," + Chr(13)
        SQL = SQL + "                Documento," + Chr(13)
        SQL = SQL + "                Data," + Chr(13)
        SQL = SQL + "                COUNT(*) AS Cont" + Chr(13)
        SQL = SQL + "           FROM EstGems" + Chr(13)
        SQL = SQL + "          WHERE ChaveNfe IN" + Chr(13)
        SQL = SQL + "                 (SELECT ChaveNfe" + Chr(13)
        SQL = SQL + "                    FROM EstGems" + Chr(13)
        SQL = SQL + "                   WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                     AND Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "                     AND EmpresaEntrada = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "                     AND TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "                     AND RegFiscal IS NOT NULL" + Chr(13)
        SQL = SQL + "                     AND Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "                     AND DocumentoEspecie NOT IN ('CE', 'CT')" + Chr(13)
        SQL = SQL + "                     AND ChaveNfe IS NOT NULL" + Chr(13)
        SQL = SQL + "                     AND TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "                GROUP BY ChaveNfe" + Chr(13)
        SQL = SQL + "                  HAVING COUNT(*) > 1)" + Chr(13)
        SQL = SQL + "       GROUP BY ChaveNfe," + Chr(13)
        SQL = SQL + "                Documento," + Chr(13)
        SQL = SQL + "                Data) TbErrado," + Chr(13)
        SQL = SQL + "                      EstGems Est" + Chr(13)
        SQL = SQL + "  WHERE TbErrado.Documento = Est.Documento" + Chr(13)
        SQL = SQL + "    AND TbErrado.Cont = 1" + Chr(13)
        SQL = SQL + "    AND Est.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "    AND Est.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "    AND Est.TipoGems in ('1','2')" + Chr(13)
        SQL = SQL + "    AND ROWNUM <= 5000" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       TipoMovimento   ChavNfe                                      "
            Print #1, "-----------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Documento") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(TblCons("ChaveNfe") + Space(45), 45)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA CONSTA DUPLICIDADE DE CHAVENFE É NECESSARIO CORREÇÃO !!!   "
            Print #1, "-----------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "006" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADAS DIVERGENCIA DE AGRUPAMENTO DE CFOP ALIQUOTA E CST ENTRE PRODUTOS E FISCAIS
        '****************************************************************************
        SQL = " SELECT Registro AS Registro," + Chr(13)
        SQL = SQL + " TO_NUMBER(SUBSTR(RegFiscal, 3, 9)) AS Chave," + Chr(13)
        SQL = SQL + " Empresa AS Empresa," + Chr(13)
        SQL = SQL + " Documento AS Nota," + Chr(13)
        SQL = SQL + " Data AS Data," + Chr(13)
        SQL = SQL + " TipoMovimento AS TipoMov," + Chr(13)
        SQL = SQL + " ValorTotal As Total" + Chr(13)
        SQL = SQL + " FROM EstGems" + Chr(13)
        SQL = SQL + " WHERE Registro IN" + Chr(13)
        SQL = SQL + "        (SELECT Registro" + Chr(13)
        SQL = SQL + "           FROM (SELECT Registro," + Chr(13)
        SQL = SQL + "                        Data," + Chr(13)
        SQL = SQL + "                        Cfop," + Chr(13)
        SQL = SQL + "                        Cst," + Chr(13)
        SQL = SQL + "                        Icms," + Chr(13)
        SQL = SQL + "                        Count(*) AS Cont" + Chr(13)
        SQL = SQL + "                   FROM (SELECT Est.Registro," + Chr(13)
        SQL = SQL + "                                Est.Data," + Chr(13)
        SQL = SQL + "                                It.Cfop," + Chr(13)
        SQL = SQL + "                                It.Cst," + Chr(13)
        SQL = SQL + "                                It.Icms" + Chr(13)
        SQL = SQL + "                           FROM EstGems     Est," + Chr(13)
        SQL = SQL + "                                EstGemsItem It" + Chr(13)
        SQL = SQL + "                          WHERE Est.Registro = It.Registro" + Chr(13)
        SQL = SQL + "                          AND Est.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                          AND Est.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "                          AND Est.Tipogems IN ('1', '2')" + Chr(13)
        SQL = SQL + "                          AND Est.ProprioTerceiros = 'T'" + Chr(13)
        SQL = SQL + "                          AND It.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "                     GROUP BY Est.Registro," + Chr(13)
        SQL = SQL + "                              Est.Data," + Chr(13)
        SQL = SQL + "                              It.Cfop," + Chr(13)
        SQL = SQL + "                              It.Cst," + Chr(13)
        SQL = SQL + "                              It.Icms" + Chr(13)
        SQL = SQL + "                     UNION ALL" + Chr(13)
        SQL = SQL + "                 SELECT Est2.Registro," + Chr(13)
        SQL = SQL + "                        Est2.Data," + Chr(13)
        SQL = SQL + "                        Fis.Cfop," + Chr(13)
        SQL = SQL + "                        Fis.Cst," + Chr(13)
        SQL = SQL + "                        Fis.Aliquota AS Icms" + Chr(13)
        SQL = SQL + "                   FROM EstGems        Est2," + Chr(13)
        SQL = SQL + "                        EstGemsFiscais Fis" + Chr(13)
        SQL = SQL + "                  WHERE Est2.Registro = Fis.Registro" + Chr(13)
        SQL = SQL + "                    AND Est2.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                    AND Est2.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "                    AND Est2.Tipogems IN ('1', '2')" + Chr(13)
        SQL = SQL + "                    AND Est2.ProprioTerceiros = 'T'" + Chr(13)
        SQL = SQL + "                    AND Fis.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "               GROUP BY Est2.Registro," + Chr(13)
        SQL = SQL + "                        Est2.Data," + Chr(13)
        SQL = SQL + "                        Fis.Cfop," + Chr(13)
        SQL = SQL + "                        Fis.Cst," + Chr(13)
        SQL = SQL + "                        Fis.Aliquota) A" + Chr(13)
        SQL = SQL + "            GROUP BY Registro," + Chr(13)
        SQL = SQL + "                     Data," + Chr(13)
        SQL = SQL + "                     Cfop," + Chr(13)
        SQL = SQL + "                     Cst," + Chr(13)
        SQL = SQL + "                     Icms) B" + Chr(13)
        SQL = SQL + "        WHERE Cont = 1)" + Chr(13)
        SQL = SQL + "  ORDER BY Documento," + Chr(13)
        SQL = SQL + "           Data" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Chave Integracao   Nota       TipoMovimento   Valor Total                                                    "
            Print #1, "------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(CStr(TblCons("Chave")) + Space(19), 19);
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("TipoMov") + Space(16), 16);
                Print #1, Left(Trim(PFormat(TblCons("Total"), "99999999#,##")) + Space(27), 27)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA CONSTA INCONSISTÊNCIA DE AGRUPAMENTO DE CST, ALIQUOTA E CFOP ENTRE ITENS E FISCAIS, VERIFIQUE!!!"
            Print #1, "------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "007" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADAS NOTAS CT-e SEM CHAVE ELETRONICA
        '****************************************************************************
        SQL = " SELECT Es.Registro," + Chr(13)
        SQL = SQL + "  Es.Empresa," + Chr(13)
        SQL = SQL + "  Es.ChaveCte," + Chr(13)
        SQL = SQL + "  Es.Data," + Chr(13)
        SQL = SQL + "  Es.Documento," + Chr(13)
        SQL = SQL + "  Es.Cfop," + Chr(13)
        SQL = SQL + "  Es.TipoMovimento," + Chr(13)
        SQL = SQL + "  Es.DocumentoEspecie" + Chr(13)
        SQL = SQL + " FROM Estgems Es" + Chr(13)
        SQL = SQL + " WHERE Es.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND Es.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND Es.Empresaentrada = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND Es.DocumentoEspecie IN ('CE')" + Chr(13)
        SQL = SQL + "   AND Es.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND Es.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT Codigo FROM CadTipoMovimento WHERE Transporte = 'X')" + Chr(13)
        SQL = SQL + "   AND Es.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "   AND Es.ChaveCte IS NULL" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       TipoMovimento   CFOP   Documento Especie   Chave Eletronica                         "
            Print #1, "----------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Documento") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(TblCons("CFOP") + Space(7), 7);
                Print #1, Left(TblCons("DocumentoEspecie") + Space(20), 20);
                Print #1, Left(TblCons("ChaveCte") + Space(41), 41)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA DE CONHECIMENTO ELETRÔNICO CONSTA SEM CHAVE ELETRÔNICA, VERIFIQUE!!!                  "
            Print #1, "----------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    
    If (OpcaoVerificacao = "008" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADA NOTA DE TERCEIROS SEM ITEM
        '****************************************************************************
        SQL = " SELECT Registro," + Chr(13)
        SQL = SQL + "  Empresa," + Chr(13)
        SQL = SQL + "  Data," + Chr(13)
        SQL = SQL + "  Documento," + Chr(13)
        SQL = SQL + "  TipoMovimento" + Chr(13)
        SQL = SQL + "  FROM EstGems" + Chr(13)
        SQL = SQL + "  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "  AND Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "  AND TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "  AND SituacaoDocFiscal = '00'" + Chr(13)
        SQL = SQL + "  AND TipoMovimento IN" + Chr(13)
        SQL = SQL + "           (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "  AND TipoMovimento NOT IN" + Chr(13)
        SQL = SQL + "           (SELECT Codigo" + Chr(13)
        SQL = SQL + "              FROM CadTipoMovimento" + Chr(13)
        SQL = SQL + "             WHERE (Transporte = 'X' OR TeleComunicacao = 'X' OR" + Chr(13)
        SQL = SQL + "                    EnergiaEletrica = 'X'))" + Chr(13)
        SQL = SQL + "  AND Registro NOT IN (SELECT Registro FROM EstGemsItem)" + Chr(13)
        SQL = SQL + "  AND ProprioTerceiros = 'T'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       TipoMovimento   "
            Print #1, "--------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Documento") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) DE TERCEIRO ACIMA, NÃO EXISTE O PRODUTO, VERIFIQUE!!!            "
            Print #1, "-----------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "009" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADA NOTA SEM FISCAIS
        '****************************************************************************
        SQL = " SELECT Registro," + Chr(13)
        SQL = SQL + "  Documento," + Chr(13)
        SQL = SQL + "  Empresa," + Chr(13)
        SQL = SQL + "  TipoMovimento," + Chr(13)
        SQL = SQL + "  Data" + Chr(13)
        SQL = SQL + "  FROM EstGems" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND EmpresaEntrada = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND SituacaoDocFiscal IN ('00', '06', '08')" + Chr(13)
        SQL = SQL + "   AND TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "   AND TipoMovimento NOT IN" + Chr(13)
        SQL = SQL + "       (SELECT Codigo" + Chr(13)
        SQL = SQL + "          FROM CadTipoMovimento" + Chr(13)
        SQL = SQL + "         WHERE (Transporte = 'X' OR EnergiaEletrica = 'X' OR" + Chr(13)
        SQL = SQL + "                TeleComunicacao = 'X'))" + Chr(13)
        SQL = SQL + "   AND Registro NOT IN (SELECT Registro FROM EstGemsFiscais)" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       TipoMovimento   "
            Print #1, "--------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Documento") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA, NÃO EXISTE AS FISCAIS, VERIFIQUE!!!                       "
            Print #1, "-----------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "010" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADA NOTA COM BASE E VALOR DE ICMS DIVERGENTE ENTRE CAPA E FISCAIS
        '****************************************************************************
        SQL = " SELECT * " + Chr(13)
        SQL = SQL + " FROM (SELECT Est.Registro," + Chr(13)
        SQL = SQL + "              Est.Empresa," + Chr(13)
        SQL = SQL + "              Est.Documento," + Chr(13)
        SQL = SQL + "              Est.Data," + Chr(13)
        SQL = SQL + "              NVL(Est.BaseIcms,0) AS BaseCapa," + Chr(13)
        SQL = SQL + "              NVL(Est.Icms,0) AS IcmsCapa," + Chr(13)
        SQL = SQL + "              SUM(NVL(Fis.IcmsBase,0)) AS BaseFiscais," + Chr(13)
        SQL = SQL + "              SUM(NVL(Fis.IcmsImposto,0)) AS IcmsFiscais," + Chr(13)
        SQL = SQL + "              ABS(SUM(NVL(Fis.IcmsBase,0)) - NVL(Est.BaseIcms,0)) AS DiferencaBase," + Chr(13)
        SQL = SQL + "              ABS(SUM(NVL(Fis.IcmsImposto,0)) - NVL(Est.Icms,0)) AS DiferencaIcms" + Chr(13)
        SQL = SQL + "         FROM EstGems         Est," + Chr(13)
        SQL = SQL + "              EstGemsFiscais  Fis" + Chr(13)
        SQL = SQL + "        WHERE Est.Registro = Fis.Registro" + Chr(13)
        SQL = SQL + "          AND Est.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "          AND Est.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "          AND Est.EmpresaEntrada = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "          AND Est.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "          AND Est.TipoMovimento IN" + Chr(13)
        SQL = SQL + "                   (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "          AND Est.SituacaoDocFiscal IN ('00', '06', '08')" + Chr(13)
        SQL = SQL + "     GROUP BY Est.Registro," + Chr(13)
        SQL = SQL + "              Est.Empresa," + Chr(13)
        SQL = SQL + "              Est.Documento," + Chr(13)
        SQL = SQL + "              Est.Data," + Chr(13)
        SQL = SQL + "              Est.BaseIcms," + Chr(13)
        SQL = SQL + "              Est.Icms) A" + Chr(13)
        SQL = SQL + "        WHERE DiferencaBase > 0.15" + Chr(13)
        SQL = SQL + "           OR DiferencaIcms > 0.15" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       Base_Capa   Icms_Capa   Base_Fiscais   Icms_Fiscais   Diferença Base   Diferença Icms   "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Documento") + Space(11), 11);
                Print #1, Left(Trim(TblCons("BaseCapa")) + Space(12), 12);
                Print #1, Left(Trim(TblCons("IcmsCapa")) + Space(12), 12);
                Print #1, Left(Trim(TblCons("BaseFiscais")) + Space(15), 15);
                Print #1, Left(Trim(TblCons("IcmsFiscais")) + Space(15), 15);
                Print #1, Left(Trim(TblCons("DiferencaBase")) + Space(17), 17);
                Print #1, Left(Trim(TblCons("DiferencaIcms")) + Space(17), 17)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA, OCORRE DIVERGÊNCIA DE BASE E VALOR DE ICMS ENTRE CAPA E FISCAIS, VERIFIQUE!!!        "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "011" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADA NOTA COM BASE X ALIQUOTA DIFERENTE DO ICMS
        '****************************************************************************
        SQL = " SELECT * FROM (" + Chr(13)
        SQL = SQL + " SELECT E.Registro AS Registro," + Chr(13)
        SQL = SQL + "    E.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "    E.Data AS Data," + Chr(13)
        SQL = SQL + "    E.Documento AS Nota," + Chr(13)
        SQL = SQL + "    NVL(EF.Icmsbase,0) AS BaseIcms," + Chr(13)
        SQL = SQL + "    NVL(EF.Aliquota,0) AS Aliquota," + Chr(13)
        SQL = SQL + "    TRUNC(NVL(EF.IcmsBase,0) * NVL(EF.Aliquota,0) / 100,3) AS Calc," + Chr(13)
        SQL = SQL + "    NVL(EF.IcmsImposto,0) AS ImpostoFiscais," + Chr(13)
        SQL = SQL + "    ABS(TRUNC(NVL(EF.IcmsBase,0) * NVL(EF.Aliquota,0) / 100 - NVL(EF.IcmsImposto,0),4)) AS Diferenca" + Chr(13)
        SQL = SQL + " FROM EstGems E, EstGemsFiscais EF " + Chr(13)
        SQL = SQL + "WHERE E.Registro = EF.Registro" + Chr(13)
        SQL = SQL + "  AND E.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "  AND E.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "  AND E.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "  AND E.EmpresaEntrada = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "  AND E.SituacaoDocFiscal = '00'" + Chr(13)
        SQL = SQL + "  AND E.Registro IN (SELECT Registro FROM EstgemsItem WHERE Cst = EF.Cst And Cfop = EF.Cfop And Icms = EF.Aliquota And Reducao <> 100)" + Chr(13)
        SQL = SQL + "  AND E.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "  AND NVL(EF.IcmsBase,0) * NVL(EF.Aliquota/100,0) <> NVL(EF.IcmsImposto,0)) A" + Chr(13)
        SQL = SQL + " WHERE Diferenca > '0.15' " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
                Print #1,
                Print #1, "Empresa   Data         Nota       Base_Icms   Alíquota   Base_Icms X Alíquota   Icms_Fiscais   Diferença                               "
                Print #1, "---------------------------------------------------------------------------------------------------------------------------------------"
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Print #1, Left(TblCons("Empresa") + Space(10), 10);
                    Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                    Print #1, Left(TblCons("Nota") + Space(11), 11);
                    Print #1, Left(Trim(TblCons("BaseIcms")) + Space(12), 12);
                    Print #1, Left(Trim(TblCons("Aliquota")) + Space(11), 11);
                    Print #1, Left(Trim(TblCons("Calc")) + Space(23), 23);
                    Print #1, Left(Trim(TblCons("ImpostoFiscais")) + Space(15), 15);
                    Print #1, Left(Trim(TblCons("Diferenca")) + Space(27), 27)
                    TblCons.MoveNext
                Wend
                Print #1,
                Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA, OCORRE DIVERGÊNCIA ENTRE O CÁLCULO BASE X ALÍQUOTA E O VALOR DO ICMS DA NOTA, VERIFIQUE!!!        "
                Print #1, "---------------------------------------------------------------------------------------------------------------------------------------"
                Print #1,
            End If
            Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "012" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADA NOTA DO SIMPLES NACIONAL COM ALÍQUOTA INDEVIDA
        '****************************************************************************
        SQL = "       SELECT E.EMPRESA," + Chr(13)
        SQL = SQL + "        E.DOCUMENTO AS NOTA," + Chr(13)
        SQL = SQL + "        E.DATA," + Chr(13)
        SQL = SQL + "        CP.PESSOAS AS FORNECEDOR," + Chr(13)
        SQL = SQL + "        NVL(EF.ALIQUOTASIMPLES,0) AS ALIQUOTA" + Chr(13)
        SQL = SQL + "   FROM EstgemsFiscais EF," + Chr(13)
        SQL = SQL + "        Estgems E," + Chr(13)
        SQL = SQL + "        CadFornecedor CF," + Chr(13)
        SQL = SQL + "        CodPessoas CP" + Chr(13)
        SQL = SQL + "  WHERE EF.Registro = E.Registro" + Chr(13)
        SQL = SQL + "    AND E.DocumentoEmitente = CF.Codigo" + Chr(13)
        SQL = SQL + "    AND CF.Codigo = CP.Codigo" + Chr(13)
        SQL = SQL + "    AND CP.TIPO = 'FOR'" + Chr(13)
        SQL = SQL + "    AND E.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "    AND E.EMPRESA = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "    AND E.SITUACAODOCFISCAL = '00'" + Chr(13)
        SQL = SQL + "    AND E.TIPOMOVIMENTO IN (" + Chr(13)
        SQL = SQL + "         SELECT CODIGO FROM CADTIPOMOVIMENTO WHERE LIVROSICMS = 'X')" + Chr(13)
        SQL = SQL + "    AND CF.SIMPLES = 'S'" + Chr(13)
        SQL = SQL + "    AND EF.ALIQUOTASIMPLES > 4" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
                Print #1,
                Print #1, "Empresa   Nota       Data         Fornecedor    Alíquota                                                                                  "
                Print #1, "---------------------------------------------------------------------------------------------------------------------------------------"
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Print #1, Left(TblCons("Empresa") + Space(10), 10);
                    Print #1, Left(TblCons("Nota") + Space(11), 11);
                    Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                    Print #1, Left(Trim(PFormat(TblCons("Fornecedor"), "9999999#")) + Space(14), 14);
                    Print #1, Left(Trim(TblCons("Aliquota")) + Space(11), 11)
                    TblCons.MoveNext
                Wend
                Print #1,
                Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA, O FORNECEDOR CONSTA COMO SIMPLES NACIONAL, POREM A ALIQUOTA ESTÁ INDEVIDA, VERIFIQUE!!!        "
                Print #1, "---------------------------------------------------------------------------------------------------------------------------------------"
                Print #1,
            End If
            Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "013" Or Todos = 1) Then
        '****************************************************************************
        'NOTA DO CIAP NAO ENCONTRADA NA GEMS
        '****************************************************************************
        SQL = "       SELECT L.Documento," + Chr(13)
        SQL = SQL + "        L.Produto," + Chr(13)
        SQL = SQL + "        CP.Nome AS Descritivo" + Chr(13)
        SQL = SQL + "   FROM LivCiapComponente L, LivCiapCaf LC, CadProduto CP" + Chr(13)
        SQL = SQL + "  WHERE L.Registro = LC.Registro" + Chr(13)
        SQL = SQL + "    AND L.Produto = CP.Codigo" + Chr(13)
        SQL = SQL + "    AND L.DataEntrada BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "    AND LC.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "  MINUS" + Chr(13)
        SQL = SQL + " SELECT E.Documento," + Chr(13)
        SQL = SQL + "        Ei.Produto," + Chr(13)
        SQL = SQL + "        CP2.Nome AS Descritivo" + Chr(13)
        SQL = SQL + "   FROM EstgemsItem EI, Estgems E, CadProduto CP2" + Chr(13)
        SQL = SQL + "  WHERE EI.Registro = E.Registro" + Chr(13)
        SQL = SQL + "    AND EI.Produto = CP2.Codigo" + Chr(13)
        SQL = SQL + "    AND E.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "    AND E.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "CIAP ..."
            Print #1,
            Print #1, "Documento   Produto   Descritivo                                                                                                                                     "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Documento") + Space(12), 12);
                Print #1, Left(TblCons("Produto") + Space(10), 10);
                Print #1, Left(TblCons("Descritivo") + Space(50), 50)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) MOVIMENTAÇÃO(ÕES) ACIMA CONSTA NOTA(S) DO CIAP CADASTRADAS SEM MOVIMENTO DE GEMS.     "
            Print #1, "OBS: VERIFICAR SE A NOTA DE ENTRADA FOI IMPORTADA.                                                                                                                   "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "014" Or Todos = 1) Then
        '****************************************************************************
        'CIAP NAO ENCONTRADO NO CAF
        '****************************************************************************
        SQL = "       SELECT L.Registro," + Chr(13)
        SQL = SQL + "        LC.Documento," + Chr(13)
        SQL = SQL + "        L.Produto," + Chr(13)
        SQL = SQL + "        CP.Nome AS Descritivo" + Chr(13)
        SQL = SQL + "   FROM LivCiapMov L, LivCiapComponente LC, CadProduto CP" + Chr(13)
        SQL = SQL + "  WHERE L.Registro = LC.Registro" + Chr(13)
        SQL = SQL + "    AND L.Produto = CP.Codigo" + Chr(13)
        SQL = SQL + "    AND LC.DataEntrada BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "    AND L.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "  MINUS" + Chr(13)
        SQL = SQL + " SELECT CB.Registro," + Chr(13)
        SQL = SQL + "        CB.Documento," + Chr(13)
        SQL = SQL + "        CB.Produto," + Chr(13)
        SQL = SQL + "        CP2.Nome AS Descritivo" + Chr(13)
        SQL = SQL + "   FROM CafBens CB, CadProduto CP2" + Chr(13)
        SQL = SQL + "  WHERE CB.Produto = CP2.Codigo" + Chr(13)
        SQL = SQL + "    AND CB.DataBase BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "    AND CB.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "CIAP ..."
            Print #1,
            Print #1, "Registro     Documento   Produto   Descritivo                                                                                                                                  "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Registro") + Space(13), 13);
                Print #1, Left(TblCons("Documento") + Space(12), 12);
                Print #1, Left(TblCons("Produto") + Space(10), 10);
                Print #1, Left(TblCons("Descritivo") + Space(50), 50)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) MOVIMENTAÇÃO(ÕES) ACIMA CONSTA REGISTRO DO CIAP SEM CADASTRO NO CAF.     "
            Print #1, "OBS: SE O REGISTRO NAO EXISTIR NO CAFBENS E ESTIVER CORRETO, FAVOR IGNORAR O AVISO DO AUDITOR.                                                                                                                   "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "015" Or Todos = 1) Then
        '****************************************************************************
        'DIFAL COM CFOP INCONSISTENTE
        '****************************************************************************
        SQL = "       SELECT E.Registro," + Chr(13)
        SQL = SQL + "        E.Empresa," + Chr(13)
        SQL = SQL + "        E.Documento," + Chr(13)
        SQL = SQL + "        E.Data" + Chr(13)
        SQL = SQL + "   FROM EstgemsFiscais F, Estgems E, CadEmpresa CE, Cep C" + Chr(13)
        SQL = SQL + "  WHERE F.Registro = E.Registro" + Chr(13)
        SQL = SQL + "    AND E.Empresa = CE.Codigo" + Chr(13)
        SQL = SQL + "    AND CE.Cep = C.Codigo" + Chr(13)
        SQL = SQL + "    AND C.Uf = 'RO'" + Chr(13)
        SQL = SQL + "    AND F.ValorIcmsDifal > 0" + Chr(13)
        SQL = SQL + "    AND SUBSTR(F.Cfop,2,3) NOT IN ('551', '556')" + Chr(13)
        SQL = SQL + "    AND E.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "    AND E.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "DIFAL ..."
            Print #1,
            Print #1, "Registro     Empresa  Documento   Data                                                                                                                                  "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Registro") + Space(13), 13);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(TblCons("Documento") + Space(12), 12);
                Print #1, Left(TblCons("Data") + Space(12), 12)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) MOVIMENTAÇÃO(ÕES) ACIMA CONSTA (M) NOTA (S) COM DIFAL E CFOP INCOERENTE.     "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "016" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE FATURAMENTO NOTA COM BASE X ALIQUOTA DIFERENTE DO ICMS
        '****************************************************************************
        SQL = "SELECT * FROM (" + Chr(13)
        SQL = SQL + " SELECT V.Registro AS Registro," + Chr(13)
        SQL = SQL + "  V.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "  V.DataPedido AS Data," + Chr(13)
        SQL = SQL + "  V.Nota AS Nota," + Chr(13)
        SQL = SQL + "  NVL(F.IcmsBase,0) AS BaseIcms," + Chr(13)
        SQL = SQL + "  NVL(F.Aliquota,0) AS Aliquota," + Chr(13)
        SQL = SQL + "  TRUNC(NVL(F.IcmsBase,0) * NVL(F.Aliquota,0) / 100,3) AS Calc," + Chr(13)
        SQL = SQL + "  TRUNC(NVL(F.IcmsImposto,0),3) AS ImpostoFiscais," + Chr(13)
        SQL = SQL + "  ABS(TRUNC(NVL(F.IcmsBase,0),2) * NVL(F.Aliquota,0) / 100 - NVL(F.IcmsImposto,0)) AS Diferenca" + Chr(13)
        SQL = SQL + " FROM VendaPedido        V," + Chr(13)
        SQL = SQL + "      VendaPedidoFiscais F" + Chr(13)
        SQL = SQL + "WHERE V.Registro = F.Registro" + Chr(13)
        SQL = SQL + "  AND V.Datapedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "  AND V.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "  AND V.EntSai = 'S' " + Chr(13)
        SQL = SQL + "  AND V.SituacaoDocFiscal = '00'" + Chr(13)
        SQL = SQL + "  AND V.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "  AND V.Registro IN (SELECT Registro FROM VendaPedidoItem WHERE Cst = F.Cst And Cfop = F.Cfop And Icms = F.Aliquota And Diferimento <> 100)" + Chr(13)
        SQL = SQL + "  AND NVL(F.IcmsBase,0) * NVL(F.Aliquota,0) / 100 <> NVL(F.IcmsImposto,0)) A" + Chr(13)
        SQL = SQL + " WHERE DIFERENCA > '0.15'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Print #1, "MOVIMENTAÇÕES DE FATURAMENTO ..."
                Print #1,
                Print #1, "Empresa   Data         Nota       Base_Icms   Alíquota   Base_Icms X Alíquota   Icms_Fiscais   Diferença                               "
                Print #1, "---------------------------------------------------------------------------------------------------------------------------------------"
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Print #1, Left(TblCons("Empresa") + Space(10), 10);
                    Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                    Print #1, Left(TblCons("Nota") + Space(11), 11);
                    Print #1, Left(Trim(TblCons("BaseIcms")) + Space(12), 12);
                    Print #1, Left(Trim(TblCons("Aliquota")) + Space(11), 11);
                    Print #1, Left(Trim(TblCons("Calc")) + Space(23), 23);
                    Print #1, Left(Trim(TblCons("ImpostoFiscais")) + Space(15), 15);
                    Print #1, Left(Trim(TblCons("Diferenca")) + Space(27), 27)
                    TblCons.MoveNext
                Wend
                Print #1,
                Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA, OCORRE DIVERGÊNCIA ENTRE O CÁLCULO BASE X ALÍQUOTA E O VALOR DO ICMS DA NOTA, VERIFIQUE!!!        "
                Print #1, "---------------------------------------------------------------------------------------------------------------------------------------"
                Print #1,
            End If
            Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "017" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE FATURAMENTO NOTA COM BASE E VALOR DE ICMS DIVERGENTE ENTRE CAPA E FISCAIS
        '****************************************************************************
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM (SELECT Ped.Registro," + Chr(13)
        SQL = SQL + "              Ped.Empresa," + Chr(13)
        SQL = SQL + "              Ped.Nota," + Chr(13)
        SQL = SQL + "              Ped.DataPedido," + Chr(13)
        SQL = SQL + "              NVL(Ped.BaseIcms,0) AS BaseCapa," + Chr(13)
        SQL = SQL + "              NVL(Ped.Icms,0) AS IcmsCapa," + Chr(13)
        SQL = SQL + "              SUM(NVL(Fis.IcmsBase,0)) AS BaseFiscais," + Chr(13)
        SQL = SQL + "              SUM(NVL(Fis.IcmsImposto,0)) AS IcmsFiscais," + Chr(13)
        SQL = SQL + "              ABS(SUM(NVL(Fis.IcmsBase,0)) - NVL(Ped.BaseIcms,0)) AS DiferencaBase," + Chr(13)
        SQL = SQL + "              ABS(SUM(NVL(Fis.IcmsImposto,0)) - NVL(Ped.Icms,0)) AS DiferencaIcms" + Chr(13)
        SQL = SQL + "         FROM VendaPedido        Ped," + Chr(13)
        SQL = SQL + "              VendaPedidoFiscais Fis" + Chr(13)
        SQL = SQL + "        WHERE Ped.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "          AND Fis.Registro = Ped.Registro" + Chr(13)
        SQL = SQL + "          AND Ped.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "          AND EntSai = 'S'" + Chr(13)
        SQL = SQL + "          AND Ped.TipoMovimento IN" + Chr(13)
        SQL = SQL + "                 (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "          AND Ped.SituacaoDocFiscal IN ('00', '06', '08')" + Chr(13)
        SQL = SQL + "     GROUP BY Ped.Registro" + Chr(13)
        SQL = SQL + "              ,Ped.Empresa" + Chr(13)
        SQL = SQL + "              ,Ped.DataPedido" + Chr(13)
        SQL = SQL + "              ,Ped.Nota" + Chr(13)
        SQL = SQL + "              ,Ped.BaseIcms" + Chr(13)
        SQL = SQL + "              ,Ped.Icms) A" + Chr(13)
        SQL = SQL + " WHERE DiferencaBase > 0.15" + Chr(13)
        SQL = SQL + "    OR DiferencaIcms > 0.15" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE FATURAMENTO ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       Base_Capa   Icms_Capa   Base_Fiscais   Icms_Fiscais   Diferença Base   Diferença Icms   "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("DataPedido")) + Space(13), 13);
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(Trim(TblCons("BaseCapa")) + Space(12), 12);
                Print #1, Left(Trim(TblCons("IcmsCapa")) + Space(12), 12);
                Print #1, Left(Trim(TblCons("BaseFiscais")) + Space(15), 15);
                Print #1, Left(Trim(TblCons("IcmsFiscais")) + Space(15), 15);
                Print #1, Left(Trim(TblCons("DiferencaBase")) + Space(17), 17);
                Print #1, Left(Trim(TblCons("DiferencaIcms")) + Space(17), 17)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA, OCORRE DIVERGÊNCIA DE BASE E VALOR DE ICMS ENTRE CAPA E FISCAIS, VERIFIQUE!!!        "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "018" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE SAIDA NOTA SEM FISCAIS
        '****************************************************************************
        SQL = " SELECT Registro," + Chr(13)
        SQL = SQL + "  Empresa," + Chr(13)
        SQL = SQL + "  Nota," + Chr(13)
        SQL = SQL + "  DataPedido," + Chr(13)
        SQL = SQL + "  TipoMovimento" + Chr(13)
        SQL = SQL + "  FROM VendaPedido" + Chr(13)
        SQL = SQL + "  WHERE DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "  AND Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "  AND SituacaoDocFiscal IN ('00', '06', '08')" + Chr(13)
        SQL = SQL + "  AND EntSai = 'S'" + Chr(13)
        SQL = SQL + "  AND TipoMovimento IN" + Chr(13)
        SQL = SQL + "      (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + "  AND Registro NOT IN (SELECT Registro FROM VendaPedidoFiscais)" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE FATURAMENTO ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       TipoMovimento   "
            Print #1, "--------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("DataPedido")) + Space(13), 13);
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) ACIMA, NÃO EXISTE AS FISCAIS, VERIFIQUE!!!                       "
            Print #1, "-----------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "019" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE SAIDA COM TIPO DE MOVIMENTO DE ENTRADA
        '****************************************************************************
        SQL = " SELECT Ven.Registro," + Chr(13)
        SQL = SQL + " Ven.Empresa," + Chr(13)
        SQL = SQL + " Ven.DataPedido," + Chr(13)
        SQL = SQL + " Ven.Nota," + Chr(13)
        SQL = SQL + " Ven.Destinatario AS Emitente," + Chr(13)
        SQL = SQL + " Cad.Codigo       AS TipoMovimento," + Chr(13)
        SQL = SQL + " Cad.Nome         AS DescTipoMov," + Chr(13)
        SQL = SQL + " Cad.Cfop         AS CfopTipoMov" + Chr(13)
        SQL = SQL + "  FROM VendaPedido      Ven," + Chr(13)
        SQL = SQL + "  CadTipoMovimento      Cad" + Chr(13)
        SQL = SQL + " WHERE Ven.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + " AND Ven.Tipomovimento = Cad.Codigo" + Chr(13)
        SQL = SQL + " AND Ven.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + " AND Ven.Entsai = 'S'" + Chr(13)
        SQL = SQL + " AND Cad.LivrosIcms = 'X'" + Chr(13)
        SQL = SQL + " AND NOT Cad.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
        SQL = SQL + " AND ROWNUM <= 5000" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE FATURAMENTO ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       Destinatario   TipoMovimento   Descrição TipoMovimento          CFOP TipoMovimento  "
            Print #1, "----------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("DataPedido")) + Space(13), 13);
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Emitente") + Space(15), 15);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(TblCons("DescTipoMov") + Space(33), 33);
                Print #1, Left(TblCons("CfopTipoMov") + Space(21), 21)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) NOTA(S) ACIMA IRÃO PARA O SPED FISCAL! SÓ QUE PARA O LIVRO DE SAIDA A(S) MESMA(S) NÃO SAIRA(ÃO)!     "
            Print #1, "É NECESSARIO REVISAR O CFOP VINCULADO AO TIPO DE MOVIMENTO OU CRIAR UM TIPO NOVO PARA CORREÇÃO DO PROBLEMA.           "
            Print #1, "----------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "020" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE SAIDA COM CFOP DE ENTRADA
        '****************************************************************************
        SQL = " SELECT Ped.Registro," + Chr(13)
        SQL = SQL + "  Ped.Empresa," + Chr(13)
        SQL = SQL + "  Ped.DataPedido," + Chr(13)
        SQL = SQL + "  TO_NUMBER(SUBSTR(Ped.RegFiscal, 3, 9)) AS Chave,"
        SQL = SQL + "  Ped.Nota," + Chr(13)
        SQL = SQL + "  Ped.TipoMovimento," + Chr(13)
        SQL = SQL + "  Ped.ValorTotal," + Chr(13)
        SQL = SQL + "  Fis.Cfop" + Chr(13)
        SQL = SQL + " FROM VendaPedido        Ped," + Chr(13)
        SQL = SQL + "      VendaPedidoFiscais Fis" + Chr(13)
        SQL = SQL + " WHERE Ped.Registro = Fis.Registro" + Chr(13)
        SQL = SQL + "   AND Ped.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND Ped.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND Fis.Cfop BETWEEN '1000' AND '4000'" + Chr(13)
        SQL = SQL + "   AND Fis.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "   AND Ped.TipoMovimento IN" + Chr(13)
        SQL = SQL + "         (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE FATURAMENTO ..."
            Print #1,
            Print #1, "Empresa   Data         Chave Integração   Nota       TipoMovimento   ValorTotal                      "
            Print #1, "-----------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("DataPedido")) + Space(13), 13);
                Print #1, Left(CStr(TblCons("Chave")) + Space(19), 19);
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16);
                Print #1, Left(Trim(PFormat(TblCons("ValorTotal"), "99999999#,##")) + Space(14), 14)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) NOTA(S) DE FATURAMENTO ACIMA, EXISTE CFOP DE ENTRADAS NAS FISCAIS VERIFIQUE !!!"
            Print #1, "-----------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "021" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ECF COM ECF NÃO CADASTRADA OU CADASTRADA PARA OUTRA LOJA
        '****************************************************************************
        SQL = " SELECT Registro," + Chr(13)
        SQL = SQL + "  Ecf," + Chr(13)
        SQL = SQL + "  Empresa," + Chr(13)
        SQL = SQL + "  Data" + Chr(13)
        SQL = SQL + "  FROM (" + Chr(13)
        SQL = SQL + " SELECT Registro," + Chr(13)
        SQL = SQL + "  Ecf," + Chr(13)
        SQL = SQL + "  Empresa," + Chr(13)
        SQL = SQL + "  Data" + Chr(13)
        SQL = SQL + "  FROM VendaEcf" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND ValorTotal > 0" + Chr(13)
        SQL = SQL + "   AND Ecf NOT IN (SELECT Ecf FROM LivEcf WHERE Empresa = " + MSqlStr(EmpresaAnalisada) + ")" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 5000" + Chr(13)
        SQL = SQL + "   ) A" + Chr(13)
        SQL = SQL + " GROUP BY Registro," + Chr(13)
        SQL = SQL + "          Ecf," + Chr(13)
        SQL = SQL + "          Empresa," + Chr(13)
        SQL = SQL + "          Data" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ECF ..."
            Print #1,
            Print #1, "Empresa   Data         ECF                                                                                                                                                   "
            Print #1, "-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Ecf") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) MOVIMENTAÇÃO(ÕES) ACIMA, NÃO CONSTA O CADASTRO DA ECF, EFETUE A IMPORTAÇÃO DOS DADOS CADASTRAIS OU CADASTRE PARA A LOJA QUE CONSTA AS MOVIMENTAÇÕES !!!"
            Print #1, "-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
''''    If (OpcaoVerificacao = "022" Or Todos = 1) Then
''''        '****************************************************************************
''''        'MOVIMENTAÇÃO DE ECF DIFERENÇA ENTRE CAPA E ITENS
''''        '****************************************************************************
''''        SQL = " SELECT A.Ecf," + Chr(13)
''''        SQL = SQL + "  A.Empresa," + Chr(13)
''''        SQL = SQL + "  B.Data," + Chr(13)
''''        SQL = SQL + "  A.ValorCapa," + Chr(13)
''''        SQL = SQL + "  B.ValorItem," + Chr(13)
''''        SQL = SQL + "  ABS(A.ValorCapa - B.ValorItem) AS Diferenca" + Chr(13)
''''        SQL = SQL + " FROM (SELECT Est.Registro," + Chr(13)
''''        SQL = SQL + "              Est.Ecf," + Chr(13)
''''        SQL = SQL + "              Est.Data," + Chr(13)
''''        SQL = SQL + "              Est.Empresa," + Chr(13)
''''        SQL = SQL + "   TRUNC(Est.ValorContabil, 2) As ValorCapa" + Chr(13)
''''        SQL = SQL + "         FROM Vendaecf Est" + Chr(13)
''''        SQL = SQL + "        WHERE Est.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
''''        SQL = SQL + "          AND Est.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
''''        SQL = SQL + "          AND Est.Registro IN (SELECT Registro FROM VendaEcfFiscais)" + Chr(13)
''''        SQL = SQL + "          AND Est.Ecf IN (SELECT Ecf FROM LivEcf WHERE Empresa = " + MSqlStr(EmpresaAnalisada) + ")) A," + Chr(13)
''''        SQL = SQL + "      (SELECT Est2.Registro," + Chr(13)
''''        SQL = SQL + "              Est2.Ecf," + Chr(13)
''''        SQL = SQL + "              Est2.Data," + Chr(13)
''''        SQL = SQL + "              Est2.Empresa," + Chr(13)
''''        SQL = SQL + "              SUM(It.Total) As ValorItem" + Chr(13)
''''        SQL = SQL + "         FROM VendaEcf     Est2," + Chr(13)
''''        SQL = SQL + "              VendaEcfItem It" + Chr(13)
''''        SQL = SQL + "        WHERE It.Registro = Est2.Registro" + Chr(13)
''''        SQL = SQL + "          AND Est2.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
''''        SQL = SQL + "          AND Est2.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
''''        SQL = SQL + "          AND Est2.Registro IN (SELECT Registro FROM VendaEcfFiscais)" + Chr(13)
''''        SQL = SQL + "          AND Est2.Ecf IN (SELECT Ecf FROM LivEcf WHERE Empresa = " + MSqlStr(EmpresaAnalisada) + ")" + Chr(13)
''''        SQL = SQL + "     GROUP BY Est2.Ecf," + Chr(13)
''''        SQL = SQL + "              Est2.Data," + Chr(13)
''''        SQL = SQL + "              Est2.Empresa," + Chr(13)
''''        SQL = SQL + "              Est2.Registro) B" + Chr(13)
''''        SQL = SQL + " WHERE A.Registro = B.Registro" + Chr(13)
''''        SQL = SQL + "   AND A.ValorCapa <> B.ValorItem" + Chr(13)
''''        Set TblCons = AbreTabela.SqlSELECT(SQL)
''''        If Not (TblCons.EOF) Then
''''            Print #1, "MOVIMENTAÇÃO DE ECF ..."
''''            Print #1,
''''            Print #1, "Empresa   ECF   Data         ValorCapa        ValorItem        Diferença                                                "
''''            Print #1, "------------------------------------------------------------------------------------------------------------------------"
''''            TblCons.MoveFirst
''''            While Not (TblCons.EOF)
''''                Print #1, Left(TblCons("Empresa") + Space(10), 10);
''''                Print #1, Left(TblCons("ECF") + Space(6), 6);
''''                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
''''                Print #1, Left(Trim(PFormat(TblCons("ValorCapa"), "99999999#,##")) + Space(17), 17);
''''                Print #1, Left(Trim(PFormat(TblCons("ValorItem"), "99999999#,##")) + Space(17), 17);
''''                Print #1, Left(Trim(PFormat(TblCons("Diferenca"), "99999999#,##")) + Space(27), 27)
''''                TblCons.MoveNext
''''            Wend
''''            Print #1,
''''            Print #1, "OCORRÊNCIA: PARA A MOVIMENTAÇÃO ACIMA CONSTA DIVERGENCIA ENTRE OS VALORES DA CAPA E DOS ITENS.                          "
''''            Print #1, "OBS: REPROCESSAR AS ECFs NO SUPERUS PODE SER UMA SOLUÇÃO. VERIFICAÇÃO FEITA NÃO INCLUI CANCELAMENTOS E DESCONTOS.       "
''''            Print #1, "------------------------------------------------------------------------------------------------------------------------"
''''            Print #1,
''''        End If
''''        Set TblCons = Nothing
''''    End If
    If (OpcaoVerificacao = "023" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTO DE ECF DIFERENÇA ENTRE ITENS E FISCAIS
        '****************************************************************************
        SQL = " SELECT A.Ecf," + Chr(13)
        SQL = SQL + "  A.Empresa," + Chr(13)
        SQL = SQL + "  B.Data," + Chr(13)
        SQL = SQL + "  A.ValorOper," + Chr(13)
        SQL = SQL + "  B.ValorItem," + Chr(13)
        SQL = SQL + "  ABS(A.ValorOper - B.ValorItem) AS Diferenca" + Chr(13)
        SQL = SQL + " FROM (SELECT Est.Registro," + Chr(13)
        SQL = SQL + "              Est.Ecf," + Chr(13)
        SQL = SQL + "              Est.Data," + Chr(13)
        SQL = SQL + "              Est.Empresa," + Chr(13)
        SQL = SQL + "              TRUNC(SUM(Fis.IcmsBase) + SUM(Fis.IcmsIsento) +" + Chr(13)
        SQL = SQL + "              SUM (Fis.IcmsOutras)" + Chr(13)
        SQL = SQL + "              ,2) AS ValorOper" + Chr(13)
        SQL = SQL + "         FROM VendaEcf        Est," + Chr(13)
        SQL = SQL + "              VendaEcfFiscais Fis" + Chr(13)
        SQL = SQL + "        WHERE Est.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "          AND Est.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "          AND Est.Registro = Fis.Registro" + Chr(13)
        SQL = SQL + "          AND Est.Registro IN (SELECT Registro FROM VendaEcfFiscais)" + Chr(13)
        SQL = SQL + "          AND Est.Ecf IN (SELECT ecf FROM livecf WHERE empresa = " + MSqlStr(EmpresaAnalisada) + ")" + Chr(13)
        SQL = SQL + "          GROUP BY Est.Registro," + Chr(13)
        SQL = SQL + "                   Est.Ecf," + Chr(13)
        SQL = SQL + "                   Est.Data," + Chr(13)
        SQL = SQL + "                   Est.Empresa) A," + Chr(13)
        SQL = SQL + "           (SELECT Est2.Registro," + Chr(13)
        SQL = SQL + "                   Est2.Ecf," + Chr(13)
        SQL = SQL + "                   Est2.Data," + Chr(13)
        SQL = SQL + "                   Est2.Empresa," + Chr(13)
        SQL = SQL + "                   SUM(It.Total) As ValorItem" + Chr(13)
        SQL = SQL + "              FROM VendaEcf     Est2," + Chr(13)
        SQL = SQL + "                   VendaEcfCupomItem It" + Chr(13)
        SQL = SQL + "             WHERE It.Registro = Est2.Registro" + Chr(13)
        SQL = SQL + "               AND Est2.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "               AND Est2.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "               AND Est2.Registro IN (SELECT Registro FROM VendaEcfFiscais)" + Chr(13)
        SQL = SQL + "               AND Est2.Ecf IN (SELECT Ecf FROM LivEcf WHERE Empresa = " + MSqlStr(EmpresaAnalisada) + ")" + Chr(13)
        SQL = SQL + "               GROUP BY Est2.Ecf," + Chr(13)
        SQL = SQL + "                        Est2.Data," + Chr(13)
        SQL = SQL + "                        Est2.Empresa," + Chr(13)
        SQL = SQL + "                        Est2.Registro) B" + Chr(13)
        SQL = SQL + " WHERE A.Registro = B.Registro" + Chr(13)
        SQL = SQL + "   AND A.ValorOper <> B.ValorItem" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÃO DE ECF ..."
            Print #1,
            Print #1, "Empresa   ECF   Data         ValorFiscais        ValorItem        Diferença                                             "
            Print #1, "------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(TblCons("ECF") + Space(6), 6);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("ValorOper"), "99999999#,##")) + Space(20), 20);
                Print #1, Left(Trim(PFormat(TblCons("ValorItem"), "99999999#,##")) + Space(17), 17);
                Print #1, Left(Trim(PFormat(TblCons("Diferenca"), "99999999#,##")) + Space(27), 27)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A MOVIMENTAÇÃO ACIMA CONSTA DIVERGENCIA ENTRE OS VALORES DAS FISCAIS E DOS ITENS.                      "
            Print #1, "OBS: REPROCESSAR AS ECFs NO SUPERUS PODE SER UMA SOLUÇÃO. VERIFICAÇÃO FEITA NÃO INCLUI CANCELAMENTOS E DESCONTOS.       "
            Print #1, "------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "024" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTO DE ECF DIFERENÇA ENTRE ITENS E FISCAIS
        '****************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + "         E.Registro ," + Chr(13)
        SQL = SQL + "         E.Ecf      ," + Chr(13)
        SQL = SQL + "         C.Aliquota ," + Chr(13)
        SQL = SQL + "         E.Empresa  ," + Chr(13)
        SQL = SQL + "         E.Data" + Chr(13)
        SQL = SQL + "  FROM" + Chr(13)
        SQL = SQL + "         VendaEcf E ," + Chr(13)
        SQL = SQL + "         (" + Chr(13)
        SQL = SQL + "                SELECT *" + Chr(13)
        SQL = SQL + "                FROM" + Chr(13)
        SQL = SQL + "                       (" + Chr(13)
        SQL = SQL + "                                SELECT" + Chr(13)
        SQL = SQL + "                                         Registro ," + Chr(13)
        SQL = SQL + "                                         Aliquota ," + Chr(13)
        SQL = SQL + "                                         COUNT(*) AS Cont" + Chr(13)
        SQL = SQL + "                                FROM" + Chr(13)
        SQL = SQL + "                                         (" + Chr(13)
        SQL = SQL + "                                                  SELECT" + Chr(13)
        SQL = SQL + "                                                           It.Registro AS Registro ," + Chr(13)
        SQL = SQL + "                                                           It.Aliquota AS Aliquota" + Chr(13)
        SQL = SQL + "                                                  FROM" + Chr(13)
        SQL = SQL + "                                                           VendaEcf          Ec ," + Chr(13)
        SQL = SQL + "                                                           VendaEcfCupomItem It" + Chr(13)
        SQL = SQL + "                                                  WHERE" + Chr(13)
        SQL = SQL + "                                                           Ec.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                                                           AND Ec.Empresa  = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "                                                           AND Ec.Registro = It.Registro" + Chr(13)
        SQL = SQL + "                                                           AND SUBSTR(It.Cst,2) IN ('00'," + Chr(13)
        SQL = SQL + "                                                                                    '20')" + Chr(13)
        SQL = SQL + "                                                           AND It.Total > 0" + Chr(13)
        SQL = SQL + "                                                  GROUP BY" + Chr(13)
        SQL = SQL + "                                                           It.Registro ," + Chr(13)
        SQL = SQL + "                                                           It.Aliquota" + Chr(13)
        SQL = SQL + "                                                  UNION ALL" + Chr(13)
        SQL = SQL + "                                                  SELECT" + Chr(13)
        SQL = SQL + "                                                           Fi.Registro AS Registro ," + Chr(13)
        SQL = SQL + "                                                           Fi.Aliquota AS Aliquota" + Chr(13)
        SQL = SQL + "                                                  FROM" + Chr(13)
        SQL = SQL + "                                                           Vendaecf        E ," + Chr(13)
        SQL = SQL + "                                                           VendaEcfFiscais Fi" + Chr(13)
        SQL = SQL + "                                                  WHERE" + Chr(13)
        SQL = SQL + "                                                           E.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "                                                           AND E.Empresa  = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "                                                           AND E.Registro = Fi.Registro" + Chr(13)
        SQL = SQL + "                                                           AND SUBSTR(Fi.Cst,2) IN ('00'," + Chr(13)
        SQL = SQL + "                                                                                    '20')" + Chr(13)
        SQL = SQL + "                                                  GROUP BY" + Chr(13)
        SQL = SQL + "                                                           Fi.Registro ," + Chr(13)
        SQL = SQL + "                                                           Fi.Aliquota" + Chr(13)
        SQL = SQL + "                                         )" + Chr(13)
        SQL = SQL + "                                         A" + Chr(13)
        SQL = SQL + "                                GROUP BY" + Chr(13)
        SQL = SQL + "                                         Registro ," + Chr(13)
        SQL = SQL + "                                         Aliquota" + Chr(13)
        SQL = SQL + "                       )" + Chr(13)
        SQL = SQL + "                       B" + Chr(13)
        SQL = SQL + "                WHERE" + Chr(13)
        SQL = SQL + "                       Cont = 1" + Chr(13)
        SQL = SQL + "         )" + Chr(13)
        SQL = SQL + "         C" + Chr(13)
        SQL = SQL + "  WHERE" + Chr(13)
        SQL = SQL + "         C.Registro = E.Registro" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÃO DE ECF ..."
            Print #1,
            Print #1, "Empresa   ECF   Data         Alíquota                                                                                                                                 "
            Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(TblCons("ECF") + Space(6), 6);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("Aliquota"), "99999999#,##")) + Space(11), 11)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) MOVIMENTAÇÃO(ÕES) ACIMA CONSTA DIVERGÊNCIA ENTRE AS ALÍQUOTAS DAS FISCAIS E DOS ITENS. POSSIVELMENTE OCORRERÁ ERROS NOS BLOCOS C420 E C490.     "
            Print #1, "OBS: REPROCESSAR A(S) ECF(s) NO SUPERUS PODE SER UMA SOLUÇÃO.                                                                                                         "
            Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "025" Or Todos = 1) Then
        '****************************************************************************
        'DIF MAPA X CUPOM VIEWS DE INTEGRAÇÃO
        '****************************************************************************
        SQL = "       SELECT A.ChaveRegistro," + Chr(13)
        SQL = SQL + "        A.Loja," + Chr(13)
        SQL = SQL + "        A.Ecf," + Chr(13)
        SQL = SQL + "        A.Data," + Chr(13)
        SQL = SQL + "        A.CstIcms," + Chr(13)
        SQL = SQL + "        A.BaseIcmsProdutos," + Chr(13)
        SQL = SQL + "        A.ValorIcmsProdutos," + Chr(13)
        SQL = SQL + "        B.BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "        B.ValorIcmsFiscais," + Chr(13)
        SQL = SQL + "        ABS (A.BaseIcmsProdutos-B.BaseIcmsFiscais) AS DIFBase," + Chr(13)
        SQL = SQL + "        ABS (A.ValorIcmsProdutos-B.ValorIcmsFiscais) AS DIFIcms " + Chr(13)
        SQL = SQL + "   FROM   " + Chr(13)
        SQL = SQL + "       (SELECT Ep.ChaveRegistro," + Chr(13)
        SQL = SQL + "                Ve.Codigo AS Loja," + Chr(13)
        SQL = SQL + "                Ep.Ecf AS Ecf," + Chr(13)
        SQL = SQL + "                Ep.Data AS Data," + Chr(13)
        SQL = SQL + "                Ep.CstIcms AS CstIcms," + Chr(13)
        SQL = SQL + "                SUM (Ep.BaseIcms) AS BaseIcmsProdutos," + Chr(13)
        SQL = SQL + "                SUM (Ep.ValorIcms) AS ValorIcmsProdutos " + Chr(13)
        SQL = SQL + "           FROM   " + CaminhoSistemaTerceiros + ".Vi_Sl_VendasEcf_Produtos" + Link + " Ep," + Chr(13)
        SQL = SQL + "                VinculoEmpresa Ve," + Chr(13)
        SQL = SQL + "                " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
        SQL = SQL + "                " + CaminhoSistemaTerceiros + ".Lojas_Pdv" + Link + " Lp " + Chr(13)
        SQL = SQL + "          WHERE Ep.Ecf = Lp.Pdv " + Chr(13)
        SQL = SQL + "            AND   Ep.Loja = Lp.Loja " + Chr(13)
        SQL = SQL + "            AND   Ep.Loja = L.Codigo " + Chr(13)
        SQL = SQL + "            AND   L.NumeroLoja = TO_NUMBER (Ve.Empresa)" + Chr(13)
        SQL = SQL + "            AND   Lp.Status = 'A' " + Chr(13)
        SQL = SQL + "            AND   Lp.MODDOCFISCAL IN ('59','65')" + Chr(13)
        SQL = SQL + "            AND   Ep.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "            AND   Ep.CstIcms = '000' " + Chr(13)
        SQL = SQL + "            AND   Ep.Total > 0" + Chr(13)
        SQL = SQL + "            AND   Ve.Codigo = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "          GROUP BY Ep.ChaveRegistro," + Chr(13)
        SQL = SQL + "                   Ve.Codigo," + Chr(13)
        SQL = SQL + "                   Ep.Ecf," + Chr(13)
        SQL = SQL + "                   Ep.Data," + Chr(13)
        SQL = SQL + "                   Ep.CstIcms) A," + Chr(13)
        SQL = SQL + "       (SELECT Ef.ChaveRegistro," + Chr(13)
        SQL = SQL + "                Ve.Codigo AS Loja," + Chr(13)
        SQL = SQL + "                Ef.Pdv AS Ecf," + Chr(13)
        SQL = SQL + "                Ef.Emissao AS Data," + Chr(13)
        SQL = SQL + "                Ef.Cst_Icms AS CstIcms," + Chr(13)
        SQL = SQL + "                SUM (Ef.IcmsBase) AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                SUM (Ef.IcmsImposto) AS ValorIcmsFiscais " + Chr(13)
        SQL = SQL + "           FROM   " + CaminhoSistemaTerceiros + ".Vi_Sl_VendasEcf_Fiscais" + Link + " Ef," + Chr(13)
        SQL = SQL + "                VinculoEmpresa Ve," + Chr(13)
        SQL = SQL + "                " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
        SQL = SQL + "                " + CaminhoSistemaTerceiros + ".Lojas_Pdv" + Link + " Lp2 " + Chr(13)
        SQL = SQL + "          WHERE Ef.Pdv = Lp2.Pdv " + Chr(13)
        SQL = SQL + "            AND   Ef.Loja = Lp2.Loja " + Chr(13)
        SQL = SQL + "            AND   Ef.Loja = L.Codigo " + Chr(13)
        SQL = SQL + "            AND   L.NumeroLoja = TO_NUMBER (Ve.Empresa)" + Chr(13)
        SQL = SQL + "            AND   Lp2.Status = 'A' " + Chr(13)
        SQL = SQL + "            AND   Lp2.MODDOCFISCAL IN ('59','65')" + Chr(13)
        SQL = SQL + "            AND   Ef.Emissao BETWEEN " + MSqlDat(TxtDataInicio) + " AND   " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "            AND   Ef.Cst_Icms = '000' " + Chr(13)
        SQL = SQL + "            AND   Ve.Codigo = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "          GROUP BY Ef.ChaveRegistro," + Chr(13)
        SQL = SQL + "                   Ve.Codigo," + Chr(13)
        SQL = SQL + "                   Ef.Pdv," + Chr(13)
        SQL = SQL + "                   Ef.Emissao," + Chr(13)
        SQL = SQL + "                   Ef.Cst_Icms) B " + Chr(13)
        SQL = SQL + "          WHERE A.ChaveRegistro = B.ChaveRegistro " + Chr(13)
        SQL = SQL + "            AND    (A.BaseIcmsProdutos<>B.BaseIcmsFiscais " + Chr(13)
        SQL = SQL + "             OR A.ValorIcmsProdutos<>B.ValorIcmsFiscais)" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÃO DE ECF ..."
            Print #1,
            Print #1, "Empresa   Ecf   Data        BaseIcmsCupom    ImpostoCupom     BaseIcmsMapa    ImpostoMapa    DifBase   DifImposto                                                                                                                                 "
            Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Loja") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Ecf")) + Space(6), 6);
                Print #1, Left(CStr(TblCons("Data")) + Space(12), 12);
                Print #1, Left(Trim(PFormat(TblCons("BaseIcmsProdutos"), "99999999#,##")) + Space(17), 17);
                Print #1, Left(Trim(PFormat(TblCons("ValorIcmsProdutos"), "99999999#,##")) + Space(17), 17);
                Print #1, Left(Trim(PFormat(TblCons("BaseIcmsFiscais"), "99999999#,##")) + Space(16), 16);
                Print #1, Left(Trim(PFormat(TblCons("ValorIcmsFiscais"), "99999999#,##")) + Space(15), 15);
                Print #1, Left(Trim(PFormat(TblCons("DifBase"), "99999999#,##")) + Space(10), 10);
                Print #1, Left(Trim(PFormat(TblCons("DifIcms"), "99999999#,##")) + Space(10), 10)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA A(S) MOVIMENTAÇÃO(ÕES) ACIMA CONSTA DIVERGÊNCIA NA BASE E/OU IMPOSTO DE ICMS, ENTRE MAPA RESUMO E DETALHES.     "
            Print #1, "OBS: REPROCESSAR A(S) ECF(s) NO SUPERUS PODE SER UMA SOLUÇÃO.                                                                                                                   "
            Print #1, "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    Close
    Me.Caption = Titulo
    Screen.MousePointer = 0
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_AuditorFiscal"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_AuditorFiscal AS SELECT 1 AS OK FROM DUAL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FrmLivSped.Show
    '****************************************************************************************************************************
End Sub



