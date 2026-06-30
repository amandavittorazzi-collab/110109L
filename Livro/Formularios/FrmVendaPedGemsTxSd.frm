VERSION 5.00
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmLivVendaPedGemsTxSd 
   Caption         =   "Exportação de Vendas Pedidos para GEMS"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmVendaPedGemsTxSd.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   Picture         =   "FrmVendaPedGemsTxSd.frx":030C
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      Begin VB.TextBox TxtDatMax 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5100
         MaxLength       =   10
         TabIndex        =   12
         Top             =   4200
         Width           =   1100
      End
      Begin VB.TextBox TxtDatMin 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3330
         MaxLength       =   10
         TabIndex        =   11
         Top             =   4200
         Width           =   1100
      End
      Begin VB.ListBox ListaCfop 
         Height          =   2160
         Left            =   7000
         Sorted          =   -1  'True
         TabIndex        =   8
         Top             =   1700
         Width           =   4000
      End
      Begin VB.CheckBox ChkCfo 
         BackColor       =   &H000000FF&
         Caption         =   "Analisar Cfop de Vendas"
         ForeColor       =   &H80000005&
         Height          =   240
         Left            =   7800
         MaskColor       =   &H80000005&
         TabIndex        =   7
         Top             =   3840
         Width           =   3000
      End
      Begin VB.CommandButton CmdTodas 
         Caption         =   "Selecionar Todas"
         Height          =   465
         Left            =   3650
         TabIndex        =   6
         Top             =   3540
         Width           =   2535
      End
      Begin VB.ListBox ListaEmpresa 
         BackColor       =   &H00E3FDFB&
         Height          =   1740
         Left            =   3650
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   4
         Top             =   1700
         Width           =   2500
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   1000
         Left            =   6210
         Picture         =   "FrmVendaPedGemsTxSd.frx":064E
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5160
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   1000
         Left            =   300
         Picture         =   "FrmVendaPedGemsTxSd.frx":0958
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   5160
         Width           =   5000
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   300
         Top             =   4680
         Visible         =   0   'False
         Width           =   10905
         _ExtentX        =   19235
         _ExtentY        =   450
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmVendaPedGemsTxSd.frx":1222
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "à"
         Height          =   210
         Left            =   4680
         TabIndex        =   14
         Top             =   4230
         Width           =   90
      End
      Begin VB.Label LblProduto 
         AutoSize        =   -1  'True
         Caption         =   "Data da Análise :"
         Height          =   210
         Left            =   1890
         TabIndex        =   13
         Top             =   4230
         Width           =   1230
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         ForeColor       =   &H80000005&
         Height          =   240
         Left            =   7000
         TabIndex        =   10
         Top             =   3840
         Width           =   4000
      End
      Begin VB.Label LblCfop 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         Caption         =   "CFOPs VÁLIDOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   7000
         TabIndex        =   9
         Top             =   1455
         Width           =   4000
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   3650
         TabIndex        =   5
         Top             =   1455
         Width           =   2505
      End
      Begin VB.Image Image3 
         BorderStyle     =   1  'Fixed Single
         Height          =   2505
         Left            =   400
         Picture         =   "FrmVendaPedGemsTxSd.frx":123E
         Stretch         =   -1  'True
         Top             =   1440
         Width           =   2505
      End
      Begin VB.Label LblMsn 
         Alignment       =   2  'Center
         Caption         =   "Este modulo exporta para as  GEMS as VENDAS BASE PEDIDOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   1110
         Left            =   3030
         TabIndex        =   3
         Top             =   350
         Width           =   5295
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   795
         Left            =   240
         Picture         =   "FrmVendaPedGemsTxSd.frx":9A6A
         Stretch         =   -1  'True
         Top             =   350
         Width           =   795
      End
      Begin VB.Image Image2 
         BorderStyle     =   1  'Fixed Single
         Height          =   795
         Left            =   10290
         Picture         =   "FrmVendaPedGemsTxSd.frx":9D76
         Stretch         =   -1  'True
         Top             =   350
         Width           =   795
      End
   End
End
Attribute VB_Name = "FrmLivVendaPedGemsTxSd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CfopValido As String
'*********************************************************************************************************************************
Private Sub Form_Load()

    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    DoEvents
    Dim CfpoVal(99) As String
    '****************************************************************************************************************************
    CfpoVal(1) = "5101 VENDA DE PRODUCAO DO ESTABELEC"
    CfpoVal(2) = "5102 VENDA MERC.ADQ.OU REC. DE TERC"
    CfpoVal(3) = "5103 VENDA PROD.ESTB.EFET.FORA ESTB"
    CfpoVal(4) = "5104 VENDA REMESSA - TERCEIROS"
    CfpoVal(5) = "5107 VENDA PRODUÇÃO ESTAB.NÃO CONTR"
    CfpoVal(6) = "5108 VENDA MERC.RECEB.TERC.NAO CONT"
    CfpoVal(7) = "5111 VENDA A VISTA"
    CfpoVal(8) = "5116 VENDA DE PROD.ESTAB.P/ENT.FUT."
    CfpoVal(9) = "5118 VENDA PROD.ESTAB.P/CONTA E ORD"
    CfpoVal(10) = "5120 VENDA MAQS.IMPLEMENT.AGRICOLAS"
    CfpoVal(11) = "5405 VENDA MERC.SUBST.TRIBUTARIA"
    CfpoVal(12) = "5655 VENDA DE COMBUST.E LUBRIFICANT"
    CfpoVal(13) = "5656 VENDA COMBUST.(GAS) A US.FINAL"
    CfpoVal(14) = "6101 VENDA DE PRODUÇÃO DO ESTABELEC"
    CfpoVal(15) = "6102 VENDA MERC.ADQ.OU REC.DE TERC"
    CfpoVal(16) = "6103 VENDA PROD.ESTB.EFET.FORA ESTB"
    CfpoVal(17) = "6107 VENDA PRODUÇÃO ESTAB.NÃO CONTR"
    CfpoVal(18) = "6120 VENDA MAQS.IMPLEMENT.AGRICOLAS"
    CfpoVal(19) = "6405 VENDA DE MERC.C/SUBST.TRIB."
    CfpoVal(20) = "6655 VENDA DE COMBUST.E LUBRIFIC."
    CfpoVal(21) = "6656 VENDA COMBUST.(GAS) A US.FINAL"
    '****************************************************************************************************************************
    ListaCfop.Clear
    CfopValido = "("
    For A = 1 To 21
        CfopValido = CfopValido + MSqlStr(Left(CfpoVal(A), 4)) + ","
        ListaCfop.AddItem (CfpoVal(A))
    Next A
    CfopValido = Left(CfopValido, Len(CfopValido) - 1) + ")"
    
    '****************************************************************************************************************************
    If Transfer = UCase("LivEstLote_GeraPedido") Then
        TxtDatMin = Format(MDataPri(TblWorkEmp("Data")), "DD/MM/YYYY")
        TxtDatMax = Format(MDataUlt(TblWorkEmp("Data")), "DD/MM/YYYY")
    Else
        '****************************************************************************************************************************
        SQL = "SELECT MIN(DataPedido) FROM VendaPedido" + Chr(13)
        SQL = SQL + "            WHERE EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + "            AND  GemsOk IS NULL " + Chr(13)
        SQL = SQL + "            AND  ConferidoOk IS NOT NULL " + Chr(13)
        SQL = SQL + "            AND  CanceladoOk IS NULL " + Chr(13)
        SQL = SQL + "            AND  Nota IS NOT  NULL " + Chr(13)
        SQL = SQL + "            AND  TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
        SQL = SQL + "            AND  Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
        SQL = SQL + "            AND  DataPedido <= " + MSqlDat(TblWorkEmp("Data"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If MNull(TblCons(0)) <> "" Then
            TxtDatMin = MNull(TblCons(0))
        Else
            TxtDatMin = TblWorkEmp("Data")
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        SQL = "SELECT MAX(DataPedido) FROM VendaPedido" + Chr(13)
        SQL = SQL + "            WHERE EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + "            AND  GemsOk IS NULL " + Chr(13)
        SQL = SQL + "            AND  ConferidoOk IS NOT NULL " + Chr(13)
        SQL = SQL + "            AND  CanceladoOk IS NULL " + Chr(13)
        SQL = SQL + "            AND  Nota IS NOT  NULL " + Chr(13)
        SQL = SQL + "            AND  TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
        SQL = SQL + "            AND  Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
        SQL = SQL + "            AND  DataPedido <= " + MSqlDat(TblWorkEmp("Data"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If MNull(TblCons(0)) <> "" Then
            TxtDatMax = MNull(TblCons(0))
        Else
            TxtDatMax = TblWorkEmp("Data")
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    'ChkCfo.Value = 1
    ChkCfo.Enabled = True
    '****************************************************************************************************************************
    If Transfer = UCase("LivEstLote_GeraPedido") Then
        CarregaEmpresa
        CmdTodas_Click
        CmdImpOK_Click
    Else
        CarregaEmpresa
    End If
End Sub
Private Sub ChkCfo_Click()
    CarregaEmpresa
    If ChkCfo.Value = 1 Then
        LblCfop.Visible = True
        ListaCfop.Visible = True
'    Else
'        LblCfop.Visible = False
'        ListaCfop.Visible = False
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Codigo , Fantasia FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Empresa FROM VendaPedido" + Chr(13)
    SQL = SQL + "            WHERE EntSai = " + MSqlStr("S") + Chr(13)
    If ChkCfo.Value = 1 Then
        SQL = SQL + "            AND Cfop IN " + CfopValido + Chr(13)
    End If
    If Transfer = UCase("LivEstLote_GeraPedido") Then
       SQL = SQL + "            AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    End If
    SQL = SQL + "            AND  GemsOk IS NULL " + Chr(13)
    SQL = SQL + "            AND  ConferidoOk IS NOT NULL " + Chr(13)
    SQL = SQL + "            AND  CanceladoOk IS NULL " + Chr(13)
    SQL = SQL + "            AND  Nota IS NOT  NULL " + Chr(13)
    SQL = SQL + "            AND  TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
    SQL = SQL + "            AND  Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
    SQL = SQL + "            AND  DataPedido " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + "            )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.Selected(A) = True
           Exit For
        End If
    Next A
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdTodas_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        If CmdTodas.Caption = "Selecionar Todas" Then
           ListaEmpresa.Selected(A) = True
        Else
           ListaEmpresa.Selected(A) = False
        End If
    Next A
    ListaEmpresa.TopIndex = 0
    If CmdTodas.Caption = "Selecionar Todas" Then
       CmdTodas.Caption = "Desmarcar Todas"
    Else
       CmdTodas.Caption = "Selecionar Todas"
    End If
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    Dim Empresa As String
    Dim DataBase As String
    Dim Produto As String
    Dim Fornecedor As String
    Dim Quantidade As Double
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    For Empr = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(Empr) = True Then
            EmpCod = Left(ListaEmpresa.List(Empr), 2)
            '****************************************************************************************************************************
            If RegistroPadrao = True Then
               SQL = " SELECT Registro " + Chr(13)
               SQL = SQL + " FROM ( " + Chr(13)
               SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
               SQL = SQL + "  MINUS" + Chr(13)
               SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
               SQL = SQL + "  )" + Chr(13)
               SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
               Set TblEstGems = AbreTabela.SqlSELECT(SQL)
               Registro = TblEstGems("Registro")
               Set TblEstGems = Nothing
            Else
                SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
                SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If IsNull(TblCons("Registro")) Then
                    Registro = EmpCod + "000001"
                Else
                    Registro = CStr(Val(TblCons("Registro")) + 1)
                End If
                Set TblCons = Nothing
            End If
            '****************************************************************************************************************************
            SQL = "SELECT DataPedido FROM VendaPedido" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
            SQL = SQL + " AND   EntSai = " + MSqlStr("S") + Chr(13)
            If ChkCfo.Value = 1 Then
                SQL = SQL + "            AND Cfop IN " + CfopValido + Chr(13)
            End If
            SQL = SQL + " AND  GemsOk IS NULL " + Chr(13)
            SQL = SQL + " AND  ConferidoOk IS NOT NULL " + Chr(13)
            SQL = SQL + " AND  CanceladoOk IS NULL " + Chr(13)
            SQL = SQL + " AND  Nota IS NOT  NULL " + Chr(13)
            SQL = SQL + " AND  TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
            SQL = SQL + " AND  Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
            SQL = SQL + " AND  DataPedido " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
            SQL = SQL + " GROUP BY DataPedido" + Chr(13)
            SQL = SQL + " ORDER BY DataPedido"
            Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************************************
            SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpCod)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Cnpj = TblCons("Cnpj")
            Set TblCons = Nothing
            '****************************************************************************************************************************
            SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + AspTip + Cnpj + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Fornecedor = TblCons("Codigo")
                Set TblCons = Nothing
                '************************************************************************************************************************
                TipoMovimento = "001"
                If CaminhoCliente = "TCP" Then TipoMovimento = "800"
                If CaminhoCliente = "GOMES" Then TipoMovimento = "811"
                If CaminhoCliente = "GOMES" And TblWorkEmp("Empresa") = "03" Then TipoMovimento = "812"
                '************************************************************************************************************************
                If TipoOracle = "INDUSTRIA" Then
                   Cfop = "5101"
                Else
                   Cfop = "5102"
                End If
                '************************************************************************************************************************
                If Not (TblConsPedido.EOF) Then
                     TblConsPedido.MoveFirst
                     While Not (TblConsPedido.EOF)
                         '********************************************************************************************************************
                         RegistroFin = Registro
                         '********************************************************************************************************************
                         MascTip = "########": MascCpo = Registro + 1: Mascara: Registro = MascRet
                         '********************************************************************************************************************
                         If RegistroPadrao = True Then
                             SQL = " SELECT Registro " + Chr(13)
                             SQL = SQL + " FROM ( " + Chr(13)
                             SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
                             SQL = SQL + "  MINUS" + Chr(13)
                             SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                             SQL = SQL + "  )" + Chr(13)
                             SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
                             Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                             Registro = TblEstGems("Registro")
                             Set TblEstGems = Nothing
                         End If
                         '********************************************************************************************************************
                         MascTip = "##/##/####": MascCpo = TblConsPedido("DataPedido"): Mascara: DataSql = MascRetSql
                         '********************************************************************************************************************
                         GoSub GeraGems
                         '****************************************************************************************************************************
                         SQL = " SELECT Produto,SUM(Quantidade) AS Quantidade,SUM(Total) AS Total," + Chr(13)
                         
                         SQL = SQL + "        SUM(BaseIcmsSt) AS BaseIcmsSt," + Chr(13)
                         SQL = SQL + "        SUM(ValorIcmsSt) AS ValorIcmsSt," + Chr(13)
                         SQL = SQL + "        SUM(BaseSt) AS BaseSt," + Chr(13)
                         SQL = SQL + "        SUM(ValorSt) AS ValorSt" + Chr(13)
                         
                         SQL = SQL + " FROM (" + Chr(13)
                         SQL = SQL + "        SELECT" + Chr(13)
                         SQL = SQL + "        NVL(V.CodOficial,V.Produto) AS Produto," + Chr(13)
                         SQL = SQL + "        SUM(V.Quantidade) AS Quantidade," + Chr(13)
                         SQL = SQL + "        SUM(V.Total) AS Total," + Chr(13)
                         
                         SQL = SQL + "        SUM(V.BaseIcmsSt) AS BaseIcmsSt," + Chr(13)
                         SQL = SQL + "        SUM(V.ValorIcmsSt) AS ValorIcmsSt," + Chr(13)
                         SQL = SQL + "        SUM(V.BaseSt) AS BaseSt," + Chr(13)
                         SQL = SQL + "        SUM(V.ValorSt) AS ValorSt" + Chr(13)
                         
                         SQL = SQL + "        FROM  VendaPedidoItem V,CadProduto P" + Chr(13)
                         SQL = SQL + "        WHERE V.Produto = P.Codigo" + Chr(13)
                         SQL = SQL + "        AND   V.Unidade = P.Unidade" + Chr(13)
                         SQL = SQL + "        AND   V.Registro IN(SELECT Registro  FROM VendaPedido" + Chr(13)
                         SQL = SQL + "                            WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                         SQL = SQL + "                            AND   EntSai = " + MSqlStr("S") + Chr(13)
                         If ChkCfo.Value = 1 Then
                            SQL = SQL + "                            AND   Cfop IN " + CfopValido + Chr(13)
                         End If
                         SQL = SQL + "                            AND   GemsOk IS NULL " + Chr(13)
                         SQL = SQL + "                            AND   ConferidoOk IS NOT NULL " + Chr(13)
                         SQL = SQL + "                            AND   CanceladoOk IS NULL " + Chr(13)
                         SQL = SQL + "                            AND   Nota IS NOT  NULL " + Chr(13)
                         SQL = SQL + "                            AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
                         SQL = SQL + "                            AND   Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
                         SQL = SQL + "                            AND   DataPedido = " + DataSql + Chr(13)
                         SQL = SQL + "                           )" + Chr(13)
                         SQL = SQL + "        AND (V.Registro,V.Produto) NOT IN (SELECT Registro,Produto FROM VendaPedidoSubItem )" + Chr(13)
                         SQL = SQL + "        GROUP BY NVL(V.CodOficial,V.Produto)" + Chr(13)
                         SQL = SQL + " UNION ALL" + Chr(13)
                         SQL = SQL + "        SELECT" + Chr(13)
                         SQL = SQL + "        NVL(V.CodOficial,V.Produto) AS Produto," + Chr(13)
                         SQL = SQL + "        SUM(V.Quantidade * P.CompraFator / P.ConversorFator) AS Quantidade," + Chr(13)
                         SQL = SQL + "        SUM(V.Total) AS Total," + Chr(13)
                         
                         SQL = SQL + "        SUM(V.BaseIcmsSt) AS BaseIcmsSt," + Chr(13)
                         SQL = SQL + "        SUM(V.ValorIcmsSt) AS ValorIcmsSt," + Chr(13)
                         SQL = SQL + "        SUM(V.BaseSt) AS BaseSt," + Chr(13)
                         SQL = SQL + "        SUM(V.ValorSt) AS ValorSt" + Chr(13)

                         SQL = SQL + "        FROM  VendaPedidoItem V,CadProduto P" + Chr(13)
                         SQL = SQL + "        WHERE V.Produto = P.Codigo" + Chr(13)
                         SQL = SQL + "        AND   V.Unidade <> P.Unidade" + Chr(13)
                         SQL = SQL + "        AND   V.Registro IN(SELECT Registro  FROM VendaPedido" + Chr(13)
                         SQL = SQL + "                            WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                         SQL = SQL + "                            AND   EntSai = " + MSqlStr("S") + Chr(13)
                         If ChkCfo.Value = 1 Then
                            SQL = SQL + "                            AND   Cfop IN " + CfopValido + Chr(13)
                         End If
                         SQL = SQL + "                            AND   GemsOk IS NULL " + Chr(13)
                         SQL = SQL + "                            AND   ConferidoOk IS NOT NULL " + Chr(13)
                         SQL = SQL + "                            AND   CanceladoOk IS NULL " + Chr(13)
                         SQL = SQL + "                            AND   Nota IS NOT  NULL " + Chr(13)
                         SQL = SQL + "                            AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
                         SQL = SQL + "                            AND   Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
                         SQL = SQL + "                            AND   DataPedido = " + DataSql + Chr(13)
                         SQL = SQL + "                           )" + Chr(13)
                         SQL = SQL + "        AND (V.Registro,V.Produto) NOT IN (SELECT Registro,Produto FROM VendaPedidoSubItem )" + Chr(13)
                         SQL = SQL + "        GROUP BY NVL(V.CodOficial,V.Produto)" + Chr(13)
                         SQL = SQL + " UNION ALL" + Chr(13)
                         SQL = SQL + "        SELECT" + Chr(13)
                         SQL = SQL + "        I.SubItem AS Produto," + Chr(13)
                         SQL = SQL + "        SUM(I.Quantidade) AS Quantidade," + Chr(13)
                         SQL = SQL + "        SUM(I.Total) AS Total," + Chr(13)
                                  
                         SQL = SQL + "        0 AS BaseIcmsSt," + Chr(13)
                         SQL = SQL + "        0 AS ValorIcmsSt," + Chr(13)
                         SQL = SQL + "        0 AS BaseSt," + Chr(13)
                         SQL = SQL + "        0 AS ValorSt" + Chr(13)
                         
                         SQL = SQL + "        FROM VendaPedidoSubItem I" + Chr(13)
                         SQL = SQL + "        WHERE I.Registro IN (" + Chr(13)
                         SQL = SQL + "                             SELECT Registro  FROM VendaPedido" + Chr(13)
                         SQL = SQL + "                             WHERE Empresa = " + MSqlStr(EmpCod)
                         SQL = SQL + "                             AND   EntSai = " + MSqlStr("S") + Chr(13)
                         If ChkCfo.Value = 1 Then
                            SQL = SQL + "                             AND   Cfop IN " + CfopValido
                         End If
                         SQL = SQL + "                             AND  GemsOk IS NULL " + Chr(13)
                         SQL = SQL + "                             AND  ConferidoOk IS NOT NULL " + Chr(13)
                         SQL = SQL + "                             AND  CanceladoOk IS NULL " + Chr(13)
                         SQL = SQL + "                             AND  Nota IS NOT  NULL " + Chr(13)
                         SQL = SQL + "                             AND  TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
                         SQL = SQL + "                             AND  Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
                         SQL = SQL + "                             AND  DataPedido = " + DataSql + Chr(13)
                         SQL = SQL + "                             )" + Chr(13)
                         SQL = SQL + "        GROUP BY I.SubItem" + Chr(13)
                         SQL = SQL + ")" + Chr(13)
                         SQL = SQL + " GROUP BY Produto"
                         SQL = SQL + " ORDER BY Produto"
                         Set TblConsPedidoItem = AbreTabela.SqlSELECT(SQL)
                         '********************************************************************************************************************
                         SQL = "SELECT COUNT(*) FROM (" + SQL + ")"
                         Set TblCons = AbreTabela.SqlSELECT(SQL)
                         Termometro.Visible = True
                         Termometro.Min = 0
                         Termometro.Value = 0
                         Termometro.Max = TblCons(0)
                         Set TblCons = Nothing
                         '********************************************************************************************************************
                         If Not (TblConsPedidoItem.EOF) Then
                             TblConsPedidoItem.MoveFirst
                             While Not (TblConsPedidoItem.EOF)
                                 Produto = TblConsPedidoItem("Produto")
                                 Quantidade = MVal(TblConsPedidoItem("Quantidade"))
                                 Embalagem = 1
                                 '************************************************************************************************************
                                 Me.Caption = "Exportando Gems de Vendas : " + Registro + "  -   " + CStr(Format(TblConsPedido("DataPedido"), "DD/MM/YY")) + "  -   " + Produto
                                 '************************************************************************************************************
                                 Total = MVal(TblConsPedidoItem("Total"))
                                 If Quantidade <> 0 Then
                                    Unitario = Total / Quantidade * Embalagem
                                 Else
                                    Unitario = 0
                                 End If
                                 DataBase = Format(TblConsPedido("DataPedido"), "DD/MM/YY")
                                 '************************************************************************************************************
                                 CustoFinal = VerificarCusto("CustoTransferencia", Produto, Empresa, DataBase)
                                 '************************************************************************************************************
                                 '****************************************************************************************************
                                 Decreto = "0000" 'Vinculo_ProdutoDecreto(Produto, DataBase, "Saida")
                                 '****************************************************************************************************************
                                 GoSub GeraGemsItem
                                 '************************************************************************************************************
                                 Set TblConsTot = Nothing
                                 '************************************************************************************************************
                                 TblConsPedidoItem.MoveNext
                                 '********************************************************************************************************************
                                 Termometro.Value = Termometro.Value + 1
                                 '********************************************************************************************************************
                                 DoEvents
                             Wend
                            '************************************************************************************************************
                            SQL = " SELECT SUM(BaseSt) AS BaseSt, SUM(ValorSt) AS ValorSt FROM EstGemsItem" + Chr(13)
                            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                            '************************************************************************************************************
                            SQL = " UPDATE EstGems SET" + Chr(13)
                            SQL = SQL + " IcmsSt = " + MSqlNum(TblConsTot("ValorSt")) + Chr(13)
                            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
                            AbreTabela.SqlSELECT (SQL)
                            '************************************************************************************************************
                         End If
                         Set TblConsPedidoItem = Nothing
                         '********************************************************************************************************************
                         TblConsPedido.MoveNext
                     Wend
               End If
            End If
            Set TblConsPedido = Nothing
            '********************************************************************************************************************
            Termometro.Visible = False
            '********************************************************************************************************************
            LblMsn = "MARCANDO PEDIDO PARA NÃO CARREGAR NOVAMENTE"
            '********************************************************************************************************************
            SQL = "UPDATE VendaPedido SET"
            SQL = SQL + " GemsOk = " + MSqlStr("X")
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
            SQL = SQL + " AND   EntSai = " + MSqlStr("S") + Chr(13)
            If ChkCfo.Value = 1 Then
                SQL = SQL + "            AND Cfop IN " + CfopValido
            End If
            SQL = SQL + " AND  GemsOk IS NULL " + Chr(13)
            SQL = SQL + " AND  ConferidoOk IS NOT NULL " + Chr(13)
            SQL = SQL + " AND  CanceladoOk IS NULL " + Chr(13)
            SQL = SQL + " AND  Nota IS NOT  NULL " + Chr(13)
            SQL = SQL + " AND  TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
            SQL = SQL + " AND  Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
            SQL = SQL + " AND  DataPedido " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    Next Empr
    '********************************************************************************************************************
    Screen.MousePointer = 0
    '********************************************************************************************************************
    Me.Caption = Titulo
    Unload Me
    Exit Sub
GeraGems:
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           MascTip = "########": MascCpo = Registro + 1: Mascara: Registro = MascRet
            '********************************************************************************************************************
            If RegistroPadrao = True Then
                SQL = " SELECT Registro " + Chr(13)
                SQL = SQL + " FROM ( " + Chr(13)
                SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
                SQL = SQL + "  MINUS" + Chr(13)
                SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
                SQL = SQL + "  )" + Chr(13)
                SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
                Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                Registro = TblEstGems("Registro")
                Set TblEstGems = Nothing
            End If
            '********************************************************************************************************************
           Set TblCons = Nothing
           GoTo GeraGems
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGems (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " TipoGems," + Chr(13)
        SQL = SQL + " EmpresaEntrada," + Chr(13)
        SQL = SQL + " EmpresaSaida," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " Prazo," + Chr(13)
        SQL = SQL + " DocumentoEmitente," + Chr(13)
        SQL = SQL + " Documento," + Chr(13)
        SQL = SQL + " DocumentoEspecie," + Chr(13)
        SQL = SQL + " DocumentoSerie," + Chr(13)
        SQL = SQL + " DocumentoData," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " CFOP," + Chr(13)
        SQL = SQL + " Ipi," + Chr(13)
        SQL = SQL + " Icms," + Chr(13)
        SQL = SQL + " IcmsSt," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " Desconto," + Chr(13)
        SQL = SQL + " BaseIpi," + Chr(13)
        SQL = SQL + " BaseIcms," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " ValorTotal," + Chr(13)
        SQL = SQL + " Aplicacao," + Chr(13)
        SQL = SQL + " DescontoItem," + Chr(13)
        SQL = SQL + " FreteItem," + Chr(13)
        SQL = SQL + " FreteAliquota," + Chr(13)
        SQL = SQL + " DespAces," + Chr(13)
        SQL = SQL + " DespAcesItem," + Chr(13)
        SQL = SQL + " DespAcesAliquota," + Chr(13)
        SQL = SQL + " Observacao," + Chr(13)
        SQL = SQL + " PagarCalcular," + Chr(13)
        SQL = SQL + " FiscaisCalcular," + Chr(13)
        SQL = SQL + " ContabilCalcular," + Chr(13)
        SQL = SQL + " ConferidoOk," + Chr(13)
        SQL = SQL + " EtiquetaOk," + Chr(13)
        SQL = SQL + " UsuarioCadastro)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                               'Registro
        SQL = SQL + MSqlStr(EmpCod) + "," + Chr(13)                                 'Empresa
        SQL = SQL + MSqlStr("7") + "," + Chr(13)                                    'TipoGems
        SQL = SQL + AspTip + "" + AspTip + "," + Chr(13)                            'EmpresaEntrada
        SQL = SQL + MSqlStr(EmpCod) + "," + Chr(13)                                 'Empresa Saida
        MascTip = "##/##/####": MascCpo = TblConsPedido("DataPedido"): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)                                      'Data
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'Prazo
        SQL = SQL + MSqlStr(Fornecedor) + "," + Chr(13)                    'DocumentoEmitente
        SQL = SQL + AspTip + Right(Registro, 6) + AspTip + "," + Chr(13)            'Documento
        SQL = SQL + AspTip + "NF" + AspTip + "," + Chr(13)                          'DocumentoEspecie
        SQL = SQL + "NULL ," + Chr(13)                                              'DocumentoSerie
        MascTip = "##/##/####": MascCpo = TblConsPedido("DataPedido"): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)                                      'DocumentoData
        SQL = SQL + MSqlStr(TipoMovimento) + "," + Chr(13)                          'TipoMovimento
        SQL = SQL + AspTip + Cfop + AspTip + "," + Chr(13)                          'CFOP
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'Ipi
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'Icms
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'IcmsST
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'SegFrete
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'Desconto
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'BaseIpi
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'BaseIcms
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'ValorContabil
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'ValorTotal
        SQL = SQL + "NULL ," + Chr(13)                                              'Aplicacao
        SQL = SQL + "NULL ," + Chr(13)                                              'DescontoItem
        SQL = SQL + "NULL ," + Chr(13)                                              'FreteItem
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'FreteAliquota
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'DespAces
        SQL = SQL + "NULL ," + Chr(13)                                              'DespAcesItem
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'DespAcesAliquota
        SQL = SQL + "NULL ," + Chr(13)                                              'Observacao
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                    'PagarCalcular
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                    'FiscaisCalcular
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                    'ContabilCalcular
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                    'ConferidoOk
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                    'EtiquetaOk
        SQL = SQL + MSqlStr(Usuariooracle) + ")" + Chr(13)                          'UsuarioCadastro
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Return
GeraGemsItem:
        '************************************************************************************************************************
        '***************************************** PEDIDO ITEM ******************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Situacao,"
        SQL = SQL + " NVL(SituacaoIpi,'00') AS SituacaoIpi," + Chr(13)
        SQL = SQL + " NVL(SituacaoPisCofinsEnt,'00') AS SituacaoPisCofinsEnt," + Chr(13)
        SQL = SQL + " NVL(SituacaoPisCofinsSai,'00') AS SituacaoPisCofinsSai" + Chr(13)
        SQL = SQL + " FROM CadProduto " + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(Produto)
        Set TblConsPro = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO EstGemsItem (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Produto," + Chr(13)
        SQL = SQL + "Embalagem," + Chr(13)
        SQL = SQL + "Quantidade," + Chr(13)
        SQL = SQL + "Total," + Chr(13)
        SQL = SQL + "Icms," + Chr(13)
        SQL = SQL + "SegFrete," + Chr(13)
        SQL = SQL + "DespAces," + Chr(13)
        SQL = SQL + "DescontoRat," + Chr(13)
        SQL = SQL + "DescontoPer," + Chr(13)
        SQL = SQL + "Desconto," + Chr(13)
        SQL = SQL + "Ipi," + Chr(13)
        SQL = SQL + "BaseIpi," + Chr(13)
        SQL = SQL + "BaseIcms," + Chr(13)
        SQL = SQL + "Reducao," + Chr(13)
        SQL = SQL + "Cfop," + Chr(13)
        SQL = SQL + "Cst," + Chr(13)
        SQL = SQL + "CstPis," + Chr(13)
        SQL = SQL + "CstCofins," + Chr(13)
        SQL = SQL + "CstIpi," + Chr(13)
        SQL = SQL + "BaseIcmsSt," + Chr(13)
        SQL = SQL + "ValorIcmsSt," + Chr(13)
        SQL = SQL + "BaseSt," + Chr(13)
        SQL = SQL + "ValorSt," + Chr(13)
        SQL = SQL + "Custo," + Chr(13)
        SQL = SQL + "Sequencia," + Chr(13)
        SQL = SQL + "Decreto" + Chr(13)
        SQL = SQL + ")" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(Produto) + "," + Chr(13)                        'Produto
        SQL = SQL + MSqlNum(1) + "," + Chr(13)                              'Embalagem
        SQL = SQL + MSqlNum(Quantidade) + "," + Chr(13)                     'Quantidade
        SQL = SQL + MSqlNum(Total) + "," + Chr(13)                          'Total
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'Icms
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'SegFrete
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'DespAces
        SQL = SQL + MSqlStr("") + "," + Chr(13)                             'DescontoRat
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'DescontoPer
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'Desconto
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'Ipi
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'BaseIpi
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'BaseIcms
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                              'Reducao
        SQL = SQL + MSqlStr(Cfop) + "," + Chr(13)                           'Cfop
        SQL = SQL + MSqlStr(TblConsPro("Situacao")) + "," + Chr(13)         'Cst
        SQL = SQL + MSqlStr(TblConsPro("SituacaoPisCofinsEnt")) + "," + Chr(13)     'Cst Pis
        SQL = SQL + MSqlStr(TblConsPro("SituacaoPisCofinsEnt")) + "," + Chr(13)     'Cst Cofins
        SQL = SQL + MSqlStr(TblConsPro("SituacaoIpi")) + "," + Chr(13)              'Cst Ipi
        SQL = SQL + MSqlNum(TblConsPedidoItem("BaseIcmsSt")) + "," + Chr(13)        'BaseIcmsSt
        SQL = SQL + MSqlNum(TblConsPedidoItem("ValorIcmsSt")) + "," + Chr(13)       'ValorIcmsSt
        SQL = SQL + MSqlNum(TblConsPedidoItem("BaseSt")) + "," + Chr(13)            'BaseSt
        SQL = SQL + MSqlNum(TblConsPedidoItem("ValorSt")) + "," + Chr(13)           'ValorSt
        SQL = SQL + MSqlNum(CustoFinal) + "," + Chr(13)                     'Custo
        SQL = SQL + MSqlStr("000000") + "," + Chr(13)                       'Sequencia
        SQL = SQL + MSqlStr(Decreto) + ")"                                  'Decreto
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Set TblConsPro = Nothing
        Return
End Sub
'*********************************************************************************************************************************
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
    TxtDatMin.BackColor = &H80000016
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatMin_LostFocus()
    TxtDatMin.BackColor = &H80000005
    If TxtDatMin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
    End If
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
    TxtDatMax.BackColor = &H80000016
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatMax_LostFocus()
    TxtDatMax.BackColor = &H80000005
    If TxtDatMax <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
