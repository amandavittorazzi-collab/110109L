VERSION 5.00
Begin VB.Form FrmLivAuditorSpedPisCofins 
   Caption         =   "Verificar Problemas nas Movimentações - EFD Contribuições"
   ClientHeight    =   6375
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11280
   Icon            =   "FrmLivAuditorSpedPisCofins.frx":0000
   LinkTopic       =   "Form1"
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
      Picture         =   "FrmLivAuditorSpedPisCofins.frx":2CCA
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
      Picture         =   "FrmLivAuditorSpedPisCofins.frx":3594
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
Attribute VB_Name = "FrmLivAuditorSpedPisCofins"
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
    ListaFiltro.AddItem (MLeftSt("01 Entrada, Verifica CST, Base, Aliquota, Valor de Pis/Cofins ou NatRec que estão Nulas", 300) + "001")
    ListaFiltro.AddItem (MLeftSt("02 Entrada, Verifica Notas com CST Pis/Cofins Tributado com Aliquota Zero", 300) + "002")
    ListaFiltro.AddItem (MLeftSt("03 Entrada, Verifica Notas com CST Pis/Cofins Não Tributado com Aliquota Diferente de Zero", 300) + "003")
    ListaFiltro.AddItem (MLeftSt("04 Entrada, Verifica Notas com CST Pis/Cofins Tributado com CFOP que não Gera Credito", 300) + "004")
    ListaFiltro.AddItem (MLeftSt("05 Entrada, Verifica Notas com CST Pis/Cofins de Saida", 300) + "005")
    ListaFiltro.AddItem (MLeftSt("06 Entrada, Verifica Notas de Importação com CFOP que não é de Importação", 300) + "006")
    ListaFiltro.AddItem (MLeftSt("07 Entrada, Verifica Notas de CTe sem Chave Eletrônica", 300) + "007")
    ListaFiltro.AddItem (MLeftSt("08 Entrada, Verifica Notas sem Items", 300) + "008")
    ListaFiltro.AddItem (MLeftSt("09 Pedidos, Verifica CST, Base, Aliquota, Valor de Pis/Cofins ou NatRec que estão Nulas", 300) + "009")
    ListaFiltro.AddItem (MLeftSt("10 Pedidos, Verifica CST Tributado com Aliquota e Valor de Pis/Cofins Zero", 300) + "010")
    ListaFiltro.AddItem (MLeftSt("11 ECF, Inconsistencia em Cadastros", 300) + "011")
    ListaFiltro.AddItem (MLeftSt("12 ECF, Verifica CST, Base, Aliquota, Valor de Pis/Cofins ou NatRec que estão Nulas", 300) + "012")
    ListaFiltro.AddItem (MLeftSt("13 ECF, Verifica CST Tributado com Aliquota e Valor de Pis/Cofins Zero", 300) + "013")
    ListaFiltro.AddItem (MLeftSt("14 ECF, Verifica VendaBruta Zero X Movimentação de Itens", 300) + "014")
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
    Dim Empresa As String
    Empresa = PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa")
    Titulo = Me.Caption
    Me.Caption = "AGUARDE ANALISANDO... "
    Screen.MousePointer = vbHourglass
    Arq = PastaLinner + "PIS_COFINS_INCONSISTENCIA.TXT"
    Open Arq For Output As #1
    '----------------------------------------------------------------------------
    Print #1, "INCONSISTÊNCIAS ENCONTRADAS. SE NÃO RETORNAR INFORMAÇÃO, FAVOR DESCONSIDERAR ARQUIVO"
    Print #1,
    If (OpcaoVerificacao = "001" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '*************** ENTRADAS, VERIFICA CST, BASE, ALIQUOTA, VALOR DE PIS/COFINS E NATREC QUE ESTÃO NULAS ***************
        '----------------------------------------------------------------------------
        SQL = " SELECT * FROM ("
        SQL = SQL + " SELECT    G.Documento AS Nota," + Chr(13)
        SQL = SQL + "       G.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "       G.Data AS Data," + Chr(13)
        SQL = SQL + "       G.TipoMovimento AS TipoMovimento," + Chr(13)
        SQL = SQL + "       G.Documento AS Documento," + Chr(13)
        SQL = SQL + "       I.Produto AS Produto," + Chr(13)
        SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
        SQL = SQL + "       NVL(I.CstPis,'NULO') AS CstPis," + Chr(13)
        SQL = SQL + "       NVL(I.CstCofins, 'NULO') AS CstCofins," + Chr(13)
        SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "       I.AliquotaPis AS AliqPis," + Chr(13)
        SQL = SQL + "       I.AliquotaCofins AS AliqCofins," + Chr(13)
        SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
        SQL = SQL + "       I.Cofins AS ValorCofins," + Chr(13)
        SQL = SQL + "       NVL(P.NatRec, 'NULO') AS NatRec" + Chr(13)
        SQL = SQL + "  FROM EstgemsItem      I," + Chr(13)
        SQL = SQL + "       Estgems          G," + Chr(13)
        SQL = SQL + "       CadProduto       P," + Chr(13)
        SQL = SQL + "       CadTipoMovimento T" + Chr(13)
        SQL = SQL + " WHERE I.Registro = G.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "   AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + Empresa + Chr(13)
        SQL = SQL + "   AND G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND G.Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "   AND G.DocumentoEspecie <> 'CT'" + Chr(13)
        SQL = SQL + "   AND T.EnergiaEletrica IS NULL" + Chr(13)
        SQL = SQL + "   AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "   AND T.TeleComunicacao IS NULL" + Chr(13)
        SQL = SQL + "   AND I.Quantidade * I.Embalagem > 0" + Chr(13)
        SQL = SQL + "   AND (I.CstPis IS NULL OR I.CstCofins IS NULL OR I.PisBase IS NULL OR" + Chr(13)
        SQL = SQL + "       I.CofinsBase IS NULL OR I.Pis IS NULL OR I.Cofins IS NULL OR" + Chr(13)
        SQL = SQL + "       I.AliquotaPis IS NULL OR I.AliquotaCofins IS NULL OR P.NatRec IS NULL)" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 20000" + Chr(13)
        SQL = SQL + " ) A " + Chr(13)
        SQL = SQL + "ORDER BY Documento " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '----------------------------------------------------------------------------
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS..."
            Print #1,
            Print #1, "Nota       Empresa  Data        TipoMovimento  Produto  Produto_Superus  CstPis  CstCofins  PIS_Base  COFINS_Base  Aliquota_PIS  Aliquota_Cofins  Valor_PIS  Valor_Cofins  NATREC"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
                Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
                Print #1, Left(TblCons("Produto") + Space(9), 9);
                Print #1, Left(TblCons("Referencia") + Space(17), 17);
                Print #1, Left(TblCons("CstPis") + Space(8), 8);
                Print #1, Left(TblCons("CstCofins") + Space(11), 11);
                If IsNull(TblCons("PisBase")) Then
                    Print #1, Left("NULO" + Space(10), 10);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("PisBase"), "9999#,##")) + Space(10), 10);
                End If
                If IsNull(TblCons("CofinsBase")) Then
                    Print #1, Left("NULO" + Space(13), 13);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("CofinsBase"), "9999#,##")) + Space(13), 13);
                End If
                If IsNull(TblCons("AliqPis")) Then
                    Print #1, Left("NULO" + Space(14), 14);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("AliqPis"), "9999#,##")) + Space(14), 14);
                End If
                If IsNull(TblCons("AliqCofins")) Then
                    Print #1, Left("NULO" + Space(17), 17);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("AliqCofins"), "9999#,##")) + Space(17), 17);
                End If
                If IsNull(TblCons("ValorPis")) Then
                    Print #1, Left("NULO" + Space(11), 11);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("ValorPis"), "9999#,##")) + Space(11), 11);
                End If
                If IsNull(TblCons("ValorCofins")) Then
                    Print #1, Left("NULO" + Space(14), 14);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("ValorCofins"), "9999#,##")) + Space(14), 14);
                End If
                Print #1, Left(TblCons("NatRec") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: NOS CAMPOS QUE CONTER ESCRITO NULO É NECESSÁRIO CORREÇÃO!!!"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    
    If (OpcaoVerificacao = "002" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '********************** ENTRADAS, VERIFICA NOTAS COM CST PIS/COFINS TRIBUTADOS COM ALIQUOTA 0 **********************
        '----------------------------------------------------------------------------
        SQL = " SELECT    * FROM (" + Chr(13)
        SQL = SQL + " SELECT    G.Documento AS Nota," + Chr(13)
        SQL = SQL + "       G.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "       G.Data AS Data," + Chr(13)
        SQL = SQL + "       G.TipoMovimento AS TipoMovimento," + Chr(13)
        SQL = SQL + "       I.Produto AS Produto," + Chr(13)
        SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
        SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
        SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
        SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "       I.AliquotaPis AS AliqPis," + Chr(13)
        SQL = SQL + "       I.AliquotaCofins AS AliqCofins," + Chr(13)
        SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
        SQL = SQL + "       I.Cofins AS ValorCofins," + Chr(13)
        SQL = SQL + "       NVL(P.NatRec, 'NULO') AS NatRec" + Chr(13)
        SQL = SQL + "  FROM EstGemsItem      I," + Chr(13)
        SQL = SQL + "       EstGems          G," + Chr(13)
        SQL = SQL + "       CadProduto       P," + Chr(13)
        SQL = SQL + "       CadTipoMovimento T" + Chr(13)
        SQL = SQL + " WHERE I.Registro = G.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "   AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + Empresa + Chr(13)
        SQL = SQL + "   AND G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND G.Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "   AND G.DocumentoEspecie <> 'CT'" + Chr(13)
        SQL = SQL + "   AND T.EnergiaEletrica IS NULL" + Chr(13)
        SQL = SQL + "   AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "   AND T.TeleComunicacao IS NULL" + Chr(13)
        SQL = SQL + "   AND I.Quantidade * I.Embalagem > 0" + Chr(13)
        SQL = SQL + "   AND I.CstPis BETWEEN '50' AND '67' " + Chr(13)
        SQL = SQL + "   AND I.CstCofins BETWEEN '50' AND '67'" + Chr(13)
        SQL = SQL + "   AND (I.AliquotaPis = 0 OR I.AliquotaCofins = 0)" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 20000" + Chr(13)
        SQL = SQL + "   ) A" + Chr(13)
        SQL = SQL + "ORDER BY Nota " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS..."
            Print #1,
            Print #1, "Nota       Empresa  Data        TipoMovimento  Produto  Produto_superus  CstPis  CstCofins  PIS_Base  COFINS_Base  Aliquota_PIS  Aliquota_Cofins  Valor_PIS  Valor_Cofins  NATREC"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
                Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
                Print #1, Left(TblCons("Produto") + Space(9), 9);
                Print #1, Left(TblCons("Referencia") + Space(17), 17);
                Print #1, Left(TblCons("CstPis") + Space(8), 8);
                Print #1, Left(TblCons("CstCofins") + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("PisBase"), "9999#,##")) + Space(10), 10);
                Print #1, Left(Trim(PFormat(TblCons("CofinsBase"), "9999#,##")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("AliqPis"), "9999#,##")) + Space(14), 14);
                Print #1, Left(Trim(PFormat(TblCons("AliqCofins"), "9999#,##")) + Space(17), 17);
                Print #1, Left(Trim(PFormat(TblCons("ValorPis"), "9999#,##")) + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("ValorCofins"), "9999#,##")) + Space(14), 14);
                Print #1, Left(TblCons("NatRec") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) NOTA(S) ACIMA CONSTA CST PIS/COFINS TRIBUTADOS, SÓ QUE ESTÃO COM ALÍQUOTA ZERO. É NECESSÁRIO CORREÇÃO!!!"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "003" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '**************** ENTRADAS, VERIFICA NOTAS COM CST PIS/COFINS NÃO TRIBUTADOS COM ALIQUOTA MAIOR QUE 0 ****************
        '----------------------------------------------------------------------------
        SQL = " SELECT    * FROM (" + Chr(13)
        SQL = SQL + " SELECT    G.Documento AS Nota," + Chr(13)
        SQL = SQL + "       G.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "       G.Data AS Data," + Chr(13)
        SQL = SQL + "       G.TipoMovimento AS TipoMovimento," + Chr(13)
        SQL = SQL + "       I.Produto AS Produto," + Chr(13)
        SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
        SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
        SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
        SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "       I.AliquotaPis AS AliqPis," + Chr(13)
        SQL = SQL + "       I.AliquotaCofins AS AliqCofins," + Chr(13)
        SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
        SQL = SQL + "       I.Cofins AS ValorCofins," + Chr(13)
        SQL = SQL + "       NVL(P.NatRec, 'NULO') AS NatRec" + Chr(13)
        SQL = SQL + "  FROM EstGemsItem      I," + Chr(13)
        SQL = SQL + "       EstGems          G," + Chr(13)
        SQL = SQL + "       CadProduto       P," + Chr(13)
        SQL = SQL + "       CadTipoMovimento T" + Chr(13)
        SQL = SQL + " WHERE I.Registro = G.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "   AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + Empresa + Chr(13)
        SQL = SQL + "   AND G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND G.Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "   AND G.DocumentoEspecie <> 'CT'" + Chr(13)
        SQL = SQL + "   AND T.EnergiaEletrica IS NULL" + Chr(13)
        SQL = SQL + "   AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "   AND T.TeleComunicacao IS NULL" + Chr(13)
        SQL = SQL + "   AND I.Quantidade * I.Embalagem > 0" + Chr(13)
        SQL = SQL + "   AND I.CstPis BETWEEN '70' AND '75' " + Chr(13)
        SQL = SQL + "   AND I.CstCofins BETWEEN '70' AND '75'" + Chr(13)
        SQL = SQL + "   AND (I.AliquotaPis > 0 OR I.AliquotaCofins > 0)" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 20000" + Chr(13)
        SQL = SQL + "   ) A" + Chr(13)
        SQL = SQL + "ORDER BY Nota " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS..."
            Print #1,
            Print #1, "Nota       Empresa  Data        TipoMovimento  Produto  Produto_superus  CstPis  CstCofins  PIS_Base  COFINS_Base  Aliquota_PIS  Aliquota_Cofins  Valor_PIS  Valor_Cofins  NATREC"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
                Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
                Print #1, Left(TblCons("Produto") + Space(9), 9);
                Print #1, Left(TblCons("Referencia") + Space(17), 17);
                Print #1, Left(TblCons("CstPis") + Space(8), 8);
                Print #1, Left(TblCons("CstCofins") + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("PisBase"), "9999#,##")) + Space(10), 10);
                Print #1, Left(Trim(PFormat(TblCons("CofinsBase"), "9999#,##")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("AliqPis"), "9999#,##")) + Space(14), 14);
                Print #1, Left(Trim(PFormat(TblCons("AliqCofins"), "9999#,##")) + Space(17), 17);
                Print #1, Left(Trim(PFormat(TblCons("ValorPis"), "9999#,##")) + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("ValorCofins"), "9999#,##")) + Space(14), 14);
                Print #1, Left(TblCons("NatRec") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) NOTA(S) ACIMA CONSTA CST PIS/COFINS NÃO TRIBUTADOS, SÓ QUE ESTÃO COM ALÍQUOTA MAIOR QUE ZERO. É NECESSÁRIO CORREÇÃO!!!"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "004" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '**************** ENTRADAS, VERIFICA NOTAS COM CST PIS/COFINS TRIBUTADOS COM CFOP QUE NÃO GERA CREDITO ****************
        '----------------------------------------------------------------------------
        SQL = " SELECT    * FROM (" + Chr(13)
        SQL = SQL + " SELECT    G.Documento AS Nota," + Chr(13)
        SQL = SQL + "       G.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "       G.Data AS Data," + Chr(13)
        SQL = SQL + "       G.TipoMovimento AS TipoMovimento," + Chr(13)
        SQL = SQL + "       I.Produto AS Produto," + Chr(13)
        SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
        SQL = SQL + "       I.Cfop AS Cfop," + Chr(13)
        SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
        SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
        SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "       I.AliquotaPis AS AliqPis," + Chr(13)
        SQL = SQL + "       I.AliquotaCofins AS AliqCofins," + Chr(13)
        SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
        SQL = SQL + "       I.Cofins AS ValorCofins," + Chr(13)
        SQL = SQL + "       NVL(P.NatRec, 'NULO') AS NatRec" + Chr(13)
        SQL = SQL + "  FROM EstGemsItem      I," + Chr(13)
        SQL = SQL + "       EstGems          G," + Chr(13)
        SQL = SQL + "       CadProduto       P," + Chr(13)
        SQL = SQL + "       CadTipoMovimento T," + Chr(13)
        SQL = SQL + "       LivCfop          L" + Chr(13)
        SQL = SQL + " WHERE I.Registro = G.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "   AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND I.Cfop = L.Codigo" + Chr(13)
        SQL = SQL + "   AND G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + Empresa + Chr(13)
        SQL = SQL + "   AND G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND G.Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "   AND G.DocumentoEspecie <> 'CT'" + Chr(13)
        SQL = SQL + "   AND T.EnergiaEletrica IS NULL" + Chr(13)
        SQL = SQL + "   AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "   AND T.TeleComunicacao IS NULL" + Chr(13)
        SQL = SQL + "   AND I.Quantidade * I.Embalagem > 0" + Chr(13)
        SQL = SQL + "   AND L.CodBaseCred IS NULL" + Chr(13)
        SQL = SQL + "   AND I.CstPis between '50' and '67'" + Chr(13)
        SQL = SQL + "   AND I.CstCofins between '50' and '67'" + Chr(13)
        SQL = SQL + "   AND (I.Aliquotapis > 0 or I.Aliquotacofins > 0)" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 20000" + Chr(13)
        SQL = SQL + "   ) A" + Chr(13)
        SQL = SQL + "ORDER BY Nota " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS..."
            Print #1,
            Print #1, "Nota       Empresa  Data        TipoMovimento  Produto  Produto_superus  CFOP  CstPis  CstCofins  PIS_Base  COFINS_Base  Aliquota_PIS  Aliquota_Cofins  Valor_PIS  Valor_Cofins  NATREC"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
                Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
                Print #1, Left(TblCons("Produto") + Space(9), 9);
                Print #1, Left(TblCons("Referencia") + Space(17), 17);
                Print #1, Left(TblCons("CFOP") + Space(6), 6);
                Print #1, Left(TblCons("CstPis") + Space(8), 8);
                Print #1, Left(TblCons("CstCofins") + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("PisBase"), "9999#,##")) + Space(10), 10);
                Print #1, Left(Trim(PFormat(TblCons("CofinsBase"), "9999#,##")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("AliqPis"), "9999#,##")) + Space(14), 14);
                Print #1, Left(Trim(PFormat(TblCons("AliqCofins"), "9999#,##")) + Space(17), 17);
                Print #1, Left(Trim(PFormat(TblCons("ValorPis"), "9999#,##")) + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("ValorCofins"), "9999#,##")) + Space(14), 14);
                Print #1, Left(TblCons("NatRec") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) NOTA(S) ACIMA CONSTA CST PIS/COFINS TRIBUTADOS, SÓ QUE ESTÃO COM CFOPs QUE NÃO GERAM CRÉDITO. É NECESSÁRIO CORREÇÃO!!!"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "005" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '******************************** ENTRADAS, VERIFICA NOTAS COM CST PIS/COFINS DE SAIDA ********************************
        '----------------------------------------------------------------------------
        SQL = " SELECT    * FROM (" + Chr(13)
        SQL = SQL + " SELECT    G.Documento AS Nota," + Chr(13)
        SQL = SQL + "       G.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "       G.Data AS Data," + Chr(13)
        SQL = SQL + "       G.TipoMovimento AS TipoMovimento," + Chr(13)
        SQL = SQL + "       I.Produto AS Produto," + Chr(13)
        SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
        SQL = SQL + "       I.CstPis AS CstPis," + Chr(13)
        SQL = SQL + "       I.CstCofins AS CstCofins," + Chr(13)
        SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "       I.AliquotaPis AS AliqPis," + Chr(13)
        SQL = SQL + "       I.AliquotaCofins AS AliqCofins," + Chr(13)
        SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
        SQL = SQL + "       I.Cofins AS ValorCofins," + Chr(13)
        SQL = SQL + "       NVL(P.NatRec, 'NULO') AS NatRec" + Chr(13)
        SQL = SQL + "  FROM EstGemsItem      I," + Chr(13)
        SQL = SQL + "       EstGems          G," + Chr(13)
        SQL = SQL + "       CadProduto       P," + Chr(13)
        SQL = SQL + "       CadTipoMovimento T" + Chr(13)
        SQL = SQL + " WHERE I.Registro = G.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "   AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + Empresa + Chr(13)
        SQL = SQL + "   AND G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND G.Cfop IN (SELECT    Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "   AND G.DocumentoEspecie <> 'CT'" + Chr(13)
        SQL = SQL + "   AND T.EnergiaEletrica IS NULL" + Chr(13)
        SQL = SQL + "   AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "   AND T.TeleComunicacao IS NULL" + Chr(13)
        SQL = SQL + "   AND I.Quantidade * I.Embalagem > 0" + Chr(13)
        SQL = SQL + "   AND I.CstPis < '50' " + Chr(13)
        SQL = SQL + "   AND I.CstCofins < '50'" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 20000" + Chr(13)
        SQL = SQL + "   ) A" + Chr(13)
        SQL = SQL + "ORDER BY Nota " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS..."
            Print #1,
            Print #1, "Nota       Empresa  Data        TipoMovimento  Produto  Produto_superus  CstPis  CstCofins  PIS_Base  COFINS_Base  Aliquota_PIS  Aliquota_Cofins  Valor_PIS  Valor_Cofins  NATREC"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
                Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
                Print #1, Left(TblCons("Produto") + Space(9), 9);
                Print #1, Left(TblCons("Referencia") + Space(17), 17);
                Print #1, Left(TblCons("CstPis") + Space(8), 8);
                Print #1, Left(TblCons("CstCofins") + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("PisBase"), "9999#,##")) + Space(10), 10);
                Print #1, Left(Trim(PFormat(TblCons("CofinsBase"), "9999#,##")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("AliqPis"), "9999#,##")) + Space(14), 14);
                Print #1, Left(Trim(PFormat(TblCons("AliqCofins"), "9999#,##")) + Space(17), 17);
                Print #1, Left(Trim(PFormat(TblCons("ValorPis"), "9999#,##")) + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("ValorCofins"), "9999#,##")) + Space(14), 14);
                Print #1, Left(TblCons("NatRec") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) NOTA(S) ACIMA CONSTA CST PIS/COFINS DE SAÍDA, SENDO A(S) MESMA(S) NOTA(S) DE ENTRADA!!!"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "006" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '*************** ERROS BLOCO M105 E M505 ***************
        '----------------------------------------------------------------------------
        'FAZER VINCULO COM ITEM PARA VER SER TEM BASE QUE GERA ERRO
        SQL = " SELECT G.Documento AS Nota, " + Chr(13)
        SQL = SQL + "  G.Empresa AS Empresa, " + Chr(13)
        SQL = SQL + "  G.Data AS Data, " + Chr(13)
        SQL = SQL + "  G.TipoMovimento As TipoMovimento, " + Chr(13)
        SQL = SQL + "  G.DocumentoEspecie AS DocumentoEspecie , " + Chr(13)
        SQL = SQL + "  G.Cfop AS Cfop, " + Chr(13)
        SQL = SQL + "  G.ImportacaoNumero AS ImportacaoNumero, "
        SQL = SQL + "  SUBSTR(G.RegFiscal, 3, 8) As ChaveRegistro " + Chr(13)
        SQL = SQL + " FROM Estgems G " + Chr(13)
        SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + Empresa + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento IN " + Chr(13)
        SQL = SQL + "         (SELECT Codigo FROM CadTipomovimento WHERE IncidentePisCofins = 'X') " + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento NOT IN " + Chr(13)
        SQL = SQL + "         (SELECT Codigo FROM CadTipomovimento WHERE EnergiaEletrica = 'X') " + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento NOT IN " + Chr(13)
        SQL = SQL + "         (SELECT Codigo FROM CadTipomovimento WHERE TeleComunicacao = 'X') " + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento NOT IN " + Chr(13)
        SQL = SQL + "         (SELECT Codigo FROM CadTipomovimento WHERE Transporte = 'X') " + Chr(13)
        SQL = SQL + "   AND G.TipoGems IN ('1', '2') " + Chr(13)
        SQL = SQL + "   AND G.DocumentoEspecie <> 'CT' " + Chr(13)
        SQL = SQL + "   AND G.ImportacaoNumero IS NOT NULL " + Chr(13)
        SQL = SQL + "   AND SUBSTR(G.Cfop, 1, 1) <> '3' "
        SQL = SQL + "   AND G.CFOP IN (SELECT Codigo FROM LivCfop WHERE CodBaseCred IS NOT NULL) "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS..."
            Print #1,
            Print #1, "Nota       Empresa  Data        TipoMovimento  Especie  Cfop  ImportacaoNumero  Chave_Superus                                                                "
            Print #1, "-------------------------------------------------------------------------------------------------------------------------------------------------------------"
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
                Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
                Print #1, Left(TblCons("DocumentoEspecie") + Space(9), 9);
                Print #1, Left(TblCons("Cfop") + Space(6), 6);
                Print #1, Left(TblCons("ImportacaoNumero") + Space(18), 18);
                Print #1, Left(TblCons("ChaveRegistro") + Space(15), 15);
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) NOTA(S) ACIMA CONSTA NÚMERO DE IMPORTAÇÃO E CFOP DIFERENTE DE IMPORTAÇÃO! PARA ESTA NOTA POSSIVELMENTE OCORRERÁ ERRO NOS BLOCOS M105 E M505."
            Print #1, "-------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "007" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADAS NOTAS CT-e SEM CHAVE ELETRONICA
        '****************************************************************************
        SQL = " SELECT Es.Registro" + Chr(13)
        SQL = SQL + "  ,Es.Empresa" + Chr(13)
        SQL = SQL + "  ,Es.ChaveCte" + Chr(13)
        SQL = SQL + "  ,Es.Data" + Chr(13)
        SQL = SQL + "  ,Es.Documento" + Chr(13)
        SQL = SQL + "  ,Es.Cfop" + Chr(13)
        SQL = SQL + "  ,Es.TipoMovimento" + Chr(13)
        SQL = SQL + "  ,Es.DocumentoEspecie" + Chr(13)
        SQL = SQL + " FROM Estgems Es" + Chr(13)
        SQL = SQL + " WHERE Es.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND Es.Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND Es.Empresaentrada = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "   AND Es.DocumentoEspecie IN ('CE')" + Chr(13)
        SQL = SQL + "   AND Es.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND Es.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT Codigo FROM CadTipoMovimento WHERE Transporte = 'X')" + Chr(13)
        SQL = SQL + "   AND Es.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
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
            Print #1, "OCORRÊNCIA: PARA AS NOTAS ACIMA DE CONHECIMENTO ELETRÔNICO CONSTA SEM CHAVE ELETRÔNICA, VERIFIQUE!!!                  "
            Print #1, "----------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "008" Or Todos = 1) Then
        '****************************************************************************
        'MOVIMENTAÇÃO DE ENTRADA NOTAS SEM ITEM
        '****************************************************************************
        SQL = " SELECT Registro" + Chr(13)
        SQL = SQL + "  ,Empresa" + Chr(13)
        SQL = SQL + "  ,Data" + Chr(13)
        SQL = SQL + "  ,Documento" + Chr(13)
        SQL = SQL + "  ,TipoMovimento" + Chr(13)
        SQL = SQL + "  FROM EstGems" + Chr(13)
        SQL = SQL + "  WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "  AND Empresa = " + MSqlStr(EmpresaAnalisada) + Chr(13)
        SQL = SQL + "  AND TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "  AND SituacaoDocFiscal = '00'" + Chr(13)
        SQL = SQL + "  AND TipoMovimento IN" + Chr(13)
        SQL = SQL + "           (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "  AND TipoMovimento NOT IN" + Chr(13)
        SQL = SQL + "           (SELECT Codigo" + Chr(13)
        SQL = SQL + "              FROM CadTipoMovimento" + Chr(13)
        SQL = SQL + "             WHERE (Transporte = 'X' OR TeleComunicacao = 'X' OR" + Chr(13)
        SQL = SQL + "                    EnergiaEletrica = 'X'))" + Chr(13)
        SQL = SQL + "  AND Registro NOT IN (SELECT Registro FROM EstGemsItem)" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ENTRADAS ..."
            Print #1,
            Print #1, "Empresa   Data         Nota       TipoMovimento                                                                             "
            Print #1, "----------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Empresa") + Space(10), 10);
                Print #1, Left(CStr(TblCons("Data")) + Space(13), 13);
                Print #1, Left(TblCons("Documento") + Space(11), 11);
                Print #1, Left(TblCons("TipoMovimento") + Space(16), 16)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: PARA AS NOTAS ACIMA, NÃO EXISTE PRODUTO, POR CONSEQUÊNCIA NÃO IRÁ PARA O ARQUIVO, VERIFIQUE!!!                  "
            Print #1, "----------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "009" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '*************** PEDIDOS, VERIFICA CST, BASE, ALIQUOTA, VALOR DE PIS/COFINS E NATREC QUE ESTÃO NULAS ***************
        '----------------------------------------------------------------------------
        SQL = " SELECT    * FROM (" + Chr(13)
        SQL = SQL + " SELECT    G.Nota AS Nota," + Chr(13)
        SQL = SQL + "       G.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "       G.DataPedido AS Data," + Chr(13)
        SQL = SQL + "       G.Tipomovimento AS TipoMovimento," + Chr(13)
        SQL = SQL + "       I.Produto AS Produto," + Chr(13)
        SQL = SQL + "       P.Referencia AS Referencia," + Chr(13)
        SQL = SQL + "       NVL(I.CstPis, 'NULO') AS CstPis," + Chr(13)
        SQL = SQL + "       NVL(I.Cstcofins, 'NULO') AS CstCofins," + Chr(13)
        SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "       I.AliquotaPis AS AliqPis," + Chr(13)
        SQL = SQL + "       I.AliquotaCofins AS AliqCofins," + Chr(13)
        SQL = SQL + "       I.Pis AS ValorPis," + Chr(13)
        SQL = SQL + "       I.Cofins AS ValorCofins," + Chr(13)
        SQL = SQL + "       NVL(FC_NatRec(G.Empresa,I.Produto,G.DataPedido),'NULO') AS NatRec" + Chr(13)
        SQL = SQL + "  FROM VendaPedido      G," + Chr(13)
        SQL = SQL + "       VendaPedidoItem  I," + Chr(13)
        SQL = SQL + "       CadTipoMovimento T," + Chr(13)
        SQL = SQL + "       CadProduto       P" + Chr(13)
        SQL = SQL + " WHERE G.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND G.EntSai = 'S'" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT    Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
        SQL = SQL + "   AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND I.Quantidade >= 0" + Chr(13)
        SQL = SQL + "   AND (I.CstPis IS NULL OR I.CstCofins IS NULL OR I.PisBase IS NULL OR" + Chr(13)
        SQL = SQL + "        I.CofinsBase IS NULL OR I.Pis IS NULL OR I.Cofins IS NULL OR" + Chr(13)
        SQL = SQL + "        I.AliquotaPis IS NULL OR I.AliquotaCofins IS NULL OR FC_NatRec(G.Empresa,I.Produto,G.DataPedido) IS NULL)" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 20000" + Chr(13)
        SQL = SQL + "   ) A" + Chr(13)
        SQL = SQL + "ORDER BY Nota " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '----------------------------------------------------------------------------
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE SAIDAS..."
            Print #1,
            Print #1, "Nota       Empresa  Data        TipoMovimento  Produto  Produto_Superus  CstPis  CstCofins  PIS_Base  COFINS_Base  Aliquota_PIS  Aliquota_Cofins  Valor_PIS  Valor_Cofins  NATREC"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
                Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
                Print #1, Left(TblCons("Produto") + Space(9), 9);
                Print #1, Left(TblCons("Referencia") + Space(17), 17);
                Print #1, Left(TblCons("CstPis") + Space(8), 8);
                Print #1, Left(TblCons("CstCofins") + Space(11), 11);
                If IsNull(TblCons("PisBase")) Then
                    Print #1, Left("NULO" + Space(10), 10);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("PisBase"), "9999#,##")) + Space(10), 10);
                End If
                If IsNull(TblCons("CofinsBase")) Then
                    Print #1, Left("NULO" + Space(13), 13);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("CofinsBase"), "9999#,##")) + Space(13), 13);
                End If
                If IsNull(TblCons("AliqPis")) Then
                    Print #1, Left("NULO" + Space(14), 14);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("AliqPis"), "9999#,##")) + Space(14), 14);
                End If
                If IsNull(TblCons("AliqCofins")) Then
                    Print #1, Left("NULO" + Space(17), 17);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("AliqCofins"), "9999#,##")) + Space(17), 17);
                End If
                If IsNull(TblCons("ValorPis")) Then
                    Print #1, Left("NULO" + Space(11), 11);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("ValorPis"), "9999#,##")) + Space(11), 11);
                End If
                If IsNull(TblCons("ValorCofins")) Then
                    Print #1, Left("NULO" + Space(14), 14);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("ValorCofins"), "9999#,##")) + Space(14), 14);
                End If
                Print #1, Left(TblCons("NatRec") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: NOS CAMPOS QUE CONTER ESCRITO NULO É NECESSÁRIO CORREÇÃO!!!"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "010" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '******************** PEDIDO, VERIFICA CST TRIBUTADO COM ALIQUOTA DE PIS/COFINS 0 E VALOR DE PIS/COFINS 0 ********************
        '----------------------------------------------------------------------------
        SQL = " SELECT    * FROM (" + Chr(13)
        SQL = SQL + " SELECT    G.Nota AS Nota," + Chr(13)
        SQL = SQL + "  G.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "  G.DataPedido AS Data," + Chr(13)
        SQL = SQL + "  G.Tipomovimento AS TipoMovimento," + Chr(13)
        SQL = SQL + "  I.Produto AS Produto," + Chr(13)
        SQL = SQL + "  P.Referencia AS Referencia," + Chr(13)
        SQL = SQL + "  I.CstPis AS CstPis," + Chr(13)
        SQL = SQL + "  I.Cstcofins AS CstCofins," + Chr(13)
        SQL = SQL + "  I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "  I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "  I.AliquotaPis AS AliqPis," + Chr(13)
        SQL = SQL + "  I.AliquotaCofins AS AliqCofins," + Chr(13)
        SQL = SQL + "  I.Pis AS ValorPis," + Chr(13)
        SQL = SQL + "  I.Cofins AS ValorCofins," + Chr(13)
        SQL = SQL + "  NVL(FC_NatRec(G.Empresa,I.Produto,G.DataPedido),'NULO') AS NatRec" + Chr(13)
        SQL = SQL + " FROM VendaPedido      G," + Chr(13)
        SQL = SQL + "      VendaPedidoItem  I," + Chr(13)
        SQL = SQL + "      CadTipoMovimento T," + Chr(13)
        SQL = SQL + "      CadProduto P" + Chr(13)
        SQL = SQL + " WHERE G.DataPedido BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND G.EntSai = 'S'" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento IN" + Chr(13)
        SQL = SQL + "          (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
        SQL = SQL + "   AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND I.Quantidade >= 0" + Chr(13)
        SQL = SQL + "   AND I.CstPis BETWEEN '01' AND '03'" + Chr(13)
        SQL = SQL + "   AND (I.AliquotaPis = 0 OR I.AliquotaCofins = 0)" + Chr(13)
        SQL = SQL + "   AND (I.Pis = 0 OR I.Cofins = 0)" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 20000" + Chr(13)
        SQL = SQL + "   ) A" + Chr(13)
        SQL = SQL + " ORDER BY Nota" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '----------------------------------------------------------------------------
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE SAIDAS..."
            Print #1,
            Print #1, "Nota       Empresa  Data        TipoMovimento  Produto  Produto_Superus  CstPis  CstCofins  PIS_Base  COFINS_Base  Aliquota_PIS  Aliquota_Cofins  Valor_PIS  Valor_Cofins  NATREC"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("Nota") + Space(11), 11);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(10), 12);
                Print #1, Left(TblCons("TipoMovimento") + Space(15), 15);
                Print #1, Left(TblCons("Produto") + Space(9), 9);
                Print #1, Left(TblCons("Referencia") + Space(17), 17);
                Print #1, Left(TblCons("CstPis") + Space(8), 8);
                Print #1, Left(TblCons("CstCofins") + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("PisBase"), "9999#,##")) + Space(10), 10);
                Print #1, Left(Trim(PFormat(TblCons("CofinsBase"), "9999#,##")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("AliqPis"), "9999#,##")) + Space(14), 14);
                Print #1, Left(Trim(PFormat(TblCons("AliqCofins"), "9999#,##")) + Space(17), 17);
                Print #1, Left(Trim(PFormat(TblCons("ValorPis"), "9999#,##")) + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("ValorCofins"), "9999#,##")) + Space(14), 14);
                Print #1, Left(TblCons("NatRec") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) MOVIMENTEÇÃO(ÕES) DE PEDIDO(S) ACIMA CONSTA CST PIS/COFINS TRIBUTADOS, SÓ QUE ESTAS, ESTÃO COM VALOR DE PIS E/OU COFINS E ALÍQUOTA ZERO. É NECESSÁRIO CORREÇÃO!!!"
            Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "011" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '******************************* ECF, VERIFICA CADASTRO DAS ECF CASO EXISTA CAMPO NULL *******************************
        '----------------------------------------------------------------------------
        SQL = " SELECT    Ecf, " + Chr(13)
        SQL = SQL + "      Empresa, " + Chr(13)
        SQL = SQL + "      Serial, " + Chr(13)
        SQL = SQL + "      NVL(Fabricante,'NULO') AS Fabricante, " + Chr(13)
        SQL = SQL + "      Aquisicao, " + Chr(13)
        SQL = SQL + "      NVL(Modelo,'NULO') AS Modelo " + Chr(13)
        SQL = SQL + " FROM LivEcf " + Chr(13)
        SQL = SQL + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
        SQL = SQL + "   AND Modelo IS NULL " + Chr(13)
        SQL = SQL + "   AND Ecf IN (SELECT    Ecf " + Chr(13)
        SQL = SQL + "                 FROM VendaEcf " + Chr(13)
        SQL = SQL + "                WHERE Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
        SQL = SQL + "                                          ) " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '----------------------------------------------------------------------------
        If Not (TblCons.EOF) Then
            Print #1, "CADASTRO DE ECF..."
            Print #1,
            Print #1, "ECF   Empresa  Aquisição  Serial                Fabricante                      Modelo                          "
            Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("ECF") + Space(4), 7);
                Print #1, Left(TblCons("Empresa") + Space(8), 9);
                Print #1, Left(PFormat(TblCons("Aquisicao"), "##/##/####") + Space(1), 13);
                Print #1, Left(TblCons("Serial") + Space(22), 22);
                Print #1, Left(TblCons("Fabricante") + Space(32), 32);
                Print #1, Left(TblCons("Modelo") + Space(32), 32)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: NOS CAMPOS QUE CONTER ESCRITO NULO É NECESSÁRIO CORREÇÃO!!!"
            Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "012" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '****************** ECF, VERIFICA CST, BASE, ALIQUOTA, VALOR DE PIS/COFINS E NATREC QUE ESTÃO NULAS *****************
        '----------------------------------------------------------------------------
        SQL = " SELECT    * FROM (" + Chr(13)
        SQL = SQL + " SELECT    C.Registro AS Registro," + Chr(13)
        SQL = SQL + "       C.ECF AS ECF," + Chr(13)
        SQL = SQL + "       C.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "       C.Data AS Data," + Chr(13)
        SQL = SQL + "       I.Produto AS Produto," + Chr(13)
        SQL = SQL + "       A.Referencia AS Referencia," + Chr(13)
        SQL = SQL + "       I.Cupom AS Cupom," + Chr(13)
        SQL = SQL + "       NVL(I.CstPis,'NULO') AS CstPis," + Chr(13)
        SQL = SQL + "       NVL(I.CstCofins,'NULO') AS CstCofins," + Chr(13)
        SQL = SQL + "       I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "       I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "       I.AliquotaPis AS AliquotaPis," + Chr(13)
        SQL = SQL + "       I.AliquotaCofins AS AliquotaCofins," + Chr(13)
        SQL = SQL + "       I.Pis AS Pis," + Chr(13)
        SQL = SQL + "       I.Cofins AS Cofins," + Chr(13)
        SQL = SQL + "       NVL(FC_NatRec(C.Empresa,i.Produto, C.Data),'NULO') As NatRec" + Chr(13)
        SQL = SQL + "  FROM VendaEcfCupomItem I," + Chr(13)
        SQL = SQL + "       VendaEcf          C," + Chr(13)
        SQL = SQL + "       CadProduto        A " + Chr(13)
        SQL = SQL + " WHERE I.Registro = C.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = A.Codigo" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "C.Empresa") + Chr(13)
        SQL = SQL + "   AND C.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND I.Total > 0" + Chr(13)
        SQL = SQL + "   AND (I.CstPis IS NULL OR I.CstCofins IS NULL OR I.PisBase IS NULL OR" + Chr(13)
        SQL = SQL + "       I.CofinsBase IS NULL OR I.AliquotaPis IS NULL OR" + Chr(13)
        SQL = SQL + "       I.AliquotaCofins IS NULL OR I.Pis IS NULL OR I.Cofins IS NULL OR" + Chr(13)
        SQL = SQL + "       FC_NatRec(C.Empresa,I.Produto, C.Data) IS NULL)" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 20000 " + Chr(13)
        SQL = SQL + "   ) A " + Chr(13)
        SQL = SQL + " ORDER BY Registro" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '----------------------------------------------------------------------------
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ECF..."
            Print #1,
            Print #1, "ECF   Empresa  Data       Produto_Linner  Produto_Superus  Cupom  CST_PIS  CST_COFINS  PIS_Base  COFINS_Base  Aliquota_PIS  Aliquota_Cofins  Valor_PIS  Valor_Cofins  NATREC"
            Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("ECF") + Space(4), 7);
                Print #1, Left(TblCons("Empresa") + Space(8), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(1), 13);
                Print #1, Left(TblCons("Produto") + Space(9), 16);
                Print #1, Left(TblCons("referencia") + Space(17), 17);
                Print #1, Left(TblCons("Cupom") + Space(12), 7);
                Print #1, Left(TblCons("CstPis") + Space(9), 9);
                Print #1, Left(TblCons("CstCofins") + Space(12), 12);
                If IsNull(TblCons("PisBase")) Then
                    Print #1, Left("NULO" + Space(10), 10);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("PisBase"), "9999#,##")) + Space(10), 10);
                End If
                If IsNull(TblCons("CofinsBase")) Then
                    Print #1, Left("NULO" + Space(13), 13);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("CofinsBase"), "9999#,##")) + Space(13), 13);
                End If
                If IsNull(TblCons("AliquotaPis")) Then
                    Print #1, Left("NULO" + Space(14), 14);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("AliquotaPis"), "9999#,##")) + Space(14), 14);
                End If
                If IsNull(TblCons("AliquotaCofins")) Then
                    Print #1, Left("NULO" + Space(17), 17);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("AliquotaCofins"), "9999#,##")) + Space(17), 17);
                End If
                If IsNull(TblCons("Pis")) Then
                    Print #1, Left("NULO" + Space(11), 11);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("Pis"), "9999#,##")) + Space(11), 11);
                End If
                If IsNull(TblCons("Cofins")) Then
                    Print #1, Left("NULO" + Space(14), 14);
                Else
                    Print #1, Left(Trim(PFormat(TblCons("Cofins"), "9999#,##")) + Space(14), 14);
                End If
                Print #1, Left(TblCons("NatRec") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: NOS CAMPOS QUE CONTER ESCRITO NULO É NECESSÁRIO CORREÇÃO!!!"
            Print #1,
        End If
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "013" Or Todos = 1) Then
        '----------------------------------------------------------------------------
        '******************** ECF, VERIFICA CST TRIBUTADO COM ALIQUOTA DE PIS/COFINS 0 E VALOR DE PIS/COFINS 0 ********************
        '----------------------------------------------------------------------------
        SQL = " SELECT    * FROM (" + Chr(13)
        SQL = SQL + " SELECT C.Registro AS Registro," + Chr(13)
        SQL = SQL + "  C.ECF AS ECF," + Chr(13)
        SQL = SQL + "  C.Empresa AS Empresa," + Chr(13)
        SQL = SQL + "  C.Data AS Data," + Chr(13)
        SQL = SQL + "  I.Produto AS Produto," + Chr(13)
        SQL = SQL + "  A.Referencia AS Referencia," + Chr(13)
        SQL = SQL + "  I.Cupom AS Cupom," + Chr(13)
        SQL = SQL + "  I.CstPis AS CstPis," + Chr(13)
        SQL = SQL + "  I.CstCofins AS CstCofins," + Chr(13)
        SQL = SQL + "  I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "  I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "  I.AliquotaPis AS AliquotaPis," + Chr(13)
        SQL = SQL + "  I.AliquotaCofins AS AliquotaCofins," + Chr(13)
        SQL = SQL + "  I.Pis AS Pis," + Chr(13)
        SQL = SQL + "  I.Cofins AS Cofins," + Chr(13)
        SQL = SQL + "  NVL(FC_NatRec(C.Empresa,i.Produto, C.Data),'NULO') As NatRec" + Chr(13)
        SQL = SQL + " FROM VendaEcfCupomItem I," + Chr(13)
        SQL = SQL + "      VendaEcf          C," + Chr(13)
        SQL = SQL + "      CadProduto        A" + Chr(13)
        SQL = SQL + " WHERE I.Registro = C.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = A.Codigo" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "C.Empresa") + Chr(13)
        SQL = SQL + "   AND C.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + "   AND I.CstPis BETWEEN '01' AND '03'" + Chr(13)
        SQL = SQL + "   AND I.Total > 0" + Chr(13)
        SQL = SQL + "   AND (I.Cofins = 0 OR I.Pis = 0)" + Chr(13)
        SQL = SQL + "   AND (I.AliquotaPis = 0 OR I.AliquotaCofins = 0)" + Chr(13)
        SQL = SQL + "   AND ROWNUM <= 20000" + Chr(13)
        SQL = SQL + "   ) A" + Chr(13)
        SQL = SQL + " ORDER BY Registro"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ECF..."
            Print #1,
            Print #1, "ECF   Empresa  Data       Produto_Linner  Produto_Superus  Cupom  CST_PIS  CST_COFINS  PIS_Base  COFINS_Base  Aliquota_PIS  Aliquota_COFINS  Valor_PIS  Valor_COFINS  NATREC"
            Print #1, "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("ECF") + Space(4), 7);
                Print #1, Left(TblCons("Empresa") + Space(8), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(1), 13);
                Print #1, Left(TblCons("Produto") + Space(9), 16);
                Print #1, Left(TblCons("referencia") + Space(17), 17);
                Print #1, Left(TblCons("Cupom") + Space(12), 7);
                Print #1, Left(TblCons("CstPis") + Space(9), 9);
                Print #1, Left(TblCons("CstCofins") + Space(12), 12);
                Print #1, Left(Trim(PFormat(TblCons("PisBase"), "9999#,##")) + Space(10), 10);
                Print #1, Left(Trim(PFormat(TblCons("CofinsBase"), "9999#,##")) + Space(13), 13);
                Print #1, Left(Trim(PFormat(TblCons("AliquotaPis"), "9999#,##")) + Space(14), 14);
                Print #1, Left(Trim(PFormat(TblCons("AliquotaCofins"), "9999#,##")) + Space(17), 17);
                Print #1, Left(Trim(PFormat(TblCons("Pis"), "9999#,##")) + Space(11), 11);
                Print #1, Left(Trim(PFormat(TblCons("Cofins"), "9999#,##")) + Space(14), 14);
                Print #1, Left(TblCons("NatRec") + Space(6), 6)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) MOVIMENTAÇÃO(ÕES) DE ECF(S) ACIMA CONSTA CST PIS/COFINS TRIBUTADOS, SÓ QUE ESTAS, ESTÃO COM VALOR DE PIS E/OU COFINS E ALÍQUOTA ZERO. É NECESSÁRIO CORREÇÃO!!!"
            Print #1,
        End If
        '----------------------------------------------------------------------------
        Set TblCons = Nothing
    End If
    If (OpcaoVerificacao = "014" Or Todos = 1) Then
        SQL = " SELECT    * FROM (" + Chr(13)
        SQL = SQL + "  SELECT CP.Registro," + Chr(13)
        SQL = SQL + "  CP.Empresa," + Chr(13)
        SQL = SQL + "  CP.Ecf," + Chr(13)
        SQL = SQL + "  CP.Data," + Chr(13)
        SQL = SQL + "  CP.TipoMovimento," + Chr(13)
        SQL = SQL + "  CP.VendaBruta AS TotalCapa," + Chr(13)
        SQL = SQL + "  SUM(IT.Total) AS TotalItem" + Chr(13)
        SQL = SQL + " FROM VendaEcf          CP," + Chr(13)
        SQL = SQL + "      VendaEcfCupomItem IT" + Chr(13)
        SQL = SQL + " WHERE CP.Data BETWEEN " + MSqlDat(TxtDataInicio) + " AND " + MSqlDat(TxtDataTermino) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "CP.Empresa") + Chr(13)
        SQL = SQL + "   AND Cp.Ecf IN (SELECT ECF FROM LivEcf WHERE Tipo NOT IN ('59', '65') AND Empresa = " + MSqlStr(EmpresaAnalisada) + ")" + Chr(13)
        SQL = SQL + "   AND CP.Registro = IT.Registro" + Chr(13)
        SQL = SQL + "   AND CP.TipoMovimento IN" + Chr(13)
        SQL = SQL + "       (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "   AND CP.VendaBruta = 0" + Chr(13)
        SQL = SQL + "   AND IT.Total > 0" + Chr(13)
        SQL = SQL + " GROUP BY CP.Registro," + Chr(13)
        SQL = SQL + "          CP.Empresa," + Chr(13)
        SQL = SQL + "          CP.Ecf," + Chr(13)
        SQL = SQL + "          CP.Data," + Chr(13)
        SQL = SQL + "          CP.TipoMovimento," + Chr(13)
        SQL = SQL + "          CP.VendaBruta" + Chr(13)
        SQL = SQL + "   ) A " + Chr(13)
        SQL = SQL + "   WHERE ROWNUM <= 20000 " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Print #1, "MOVIMENTAÇÕES DE ECF..."
            Print #1,
            Print #1, "ECF   Empresa  Data       Tipo de Movimento  Total Capa     Total Item     "
            Print #1, "---------------------------------------------------------------------------"
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, Left(TblCons("ECF") + Space(6), 6);
                Print #1, Left(TblCons("Empresa") + Space(9), 9);
                Print #1, Left(PFormat(TblCons("Data"), "##/##/####") + Space(11), 11);
                Print #1, Left(TblCons("Tipomovimento") + Space(19), 19);
                Print #1, Left(Trim(PFormat(TblCons("TotalCapa"), "999999#,##")) + Space(15), 15);
                Print #1, Left(Trim(PFormat(TblCons("TotalItem"), "999999#,##")) + Space(15), 15)
                TblCons.MoveNext
            Wend
            Print #1,
            Print #1, "OCORRÊNCIA: A(S) MOVIMENTAÇÃO(ÕES) DE ECF(S) ACIMA CONSTA VENDA BRUTA ZERO E EXISTE ITENS. É NECESSÁRIO CORREÇÃO!!!"
            Print #1,
        End If
        '----------------------------------------------------------------------------
        Set TblCons = Nothing
    End If
    Close
    Me.Caption = Titulo
    Screen.MousePointer = 0
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_AuditorContribuicoes"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_AuditorContribuicoes AS SELECT 1 AS OK FROM DUAL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FrmLivSpedPisCofins.Show
End Sub


