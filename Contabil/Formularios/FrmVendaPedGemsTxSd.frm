VERSION 5.00
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmVendaPedGemsTxSd 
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
      Begin VB.Label Label1 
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
Attribute VB_Name = "FrmVendaPedGemsTxSd"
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
    Call SqlLdrExist
    '****************************************************************************************************************************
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
    ChkCfo.Value = 1
    If _
          CaminhoCliente = "BALAU" _
       Or CaminhoCliente = "PINHAL" _
       Or CaminhoCliente = "REDE10" _
    Then
       ChkCfo.Value = 0
    End If
    '****************************************************************************************************************************
End Sub
Private Sub ChkCfo_Click()
    CarregaEmpresa
End Sub
'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Codigo , Fantasia FROM CadEmpresa"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Empresa FROM VendaPedido" + Chr(13)
    SQL = SQL + "            WHERE EntSai = " + MSqlStr("S") + Chr(13)
    If ChkCfo.Value = 1 Then
        SQL = SQL + "            AND Cfop IN " + CfopValido
    End If
    SQL = SQL + "            AND  GemsOk IS NULL " + Chr(13)
    SQL = SQL + "            AND  ConferidoOk IS NOT NULL " + Chr(13)
    SQL = SQL + "            AND  CanceladoOk IS NULL " + Chr(13)
    SQL = SQL + "            AND  Nota IS NOT  NULL " + Chr(13)
    SQL = SQL + "            AND  TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE EstoqueSaida = 'X' OR EstoqueSaidaDv = 'X')" + Chr(13)
    SQL = SQL + "            AND  Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
    SQL = SQL + "            AND  DataPedido <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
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
    Dim SqlLdrBuf As Integer
    Dim SqlLdrCpo As String
    Dim SqlLdrCol As Integer
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    For Empr = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(Empr) = True Then
            EmpCod = Left(ListaEmpresa.List(Empr), 2)
            '****************************************************************************************************************************
            SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons("Registro")) Then
                Registro = EmpCod + "000000"
            Else
                Registro = CStr(Val(TblCons("Registro")))
            End If
            Set TblCons = Nothing
            '****************************************************************************************************************************
            SQL = "SELECT DataPedido FROM VendaPedido"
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
            SQL = SQL + " AND  DataPedido <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
            SQL = SQL + " GROUP BY DataPedido"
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
                '************************************************************************************************************************
                If TipoOracle = "INDUSTRIA" Then
                   Cfop = "5101"
                Else
                   Cfop = "5102"
                End If
                '************************************************************************************************************************
                TblConsPedido.MoveFirst
                While Not (TblConsPedido.EOF)
                    '********************************************************************************************************************
                    RegistroFin = Registro
                    '********************************************************************************************************************
                    MascTip = "########": MascCpo = Registro + 1: Mascara: Registro = MascRet
                    '********************************************************************************************************************
                    MascTip = "##/##/####": MascCpo = TblConsPedido("DataPedido"): Mascara: DataSql = MascRetSql
                    '********************************************************************************************************************
                    GoSub GeraGems
                    '****************************************************************************************************************************
                    Call SqlLdrCtl(CaminhoOracle, "EstGemsItem", "C:\LINNER\ControlGemsItem.Txt", 1, False)
                    '****************************************************************************************************************************
                    SQL = " SELECT Produto,SUM(Quantidade) AS Quantidade,Sum(Total) AS Total" + Chr(13)
                    SQL = SQL + " FROM (" + Chr(13)
                    SQL = SQL + "        SELECT" + Chr(13)
                    SQL = SQL + "        NVL(V.CodOficial,V.Produto) AS Produto," + Chr(13)
                    SQL = SQL + "        Sum(V.Quantidade) AS Quantidade," + Chr(13)
                    SQL = SQL + "        Sum(V.Total) AS Total" + Chr(13)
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
                    SQL = SQL + "        Sum(V.Quantidade * P.CompraFator / P.ConversorFator) AS Quantidade," + Chr(13)
                    SQL = SQL + "        Sum(V.Total) AS Total" + Chr(13)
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
                    SQL = SQL + "        Sum(I.Quantidade) AS Quantidade," + Chr(13)
                    SQL = SQL + "        Sum(I.Total) AS Total" + Chr(13)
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
                            Decreto = Vinculo_ProdutoDecreto(Produto, DataBase)
                            '****************************************************************************************************************
                            GoSub GeraGemsItem
                            '************************************************************************************************************
                            TblConsPedidoItem.MoveNext
                            '********************************************************************************************************************
                            Termometro.Value = Termometro.Value + 1
                            '********************************************************************************************************************
                            DoEvents
                        Wend
                    End If
                    Set TblConsPedidoItem = Nothing
                    '************************************************************************************************************************
                    LblMsn = "EXPORTANDO PRODUTOS"
                    '********************************************************************************************************************
                    Close #1
                    '********************************************************************************************************************
                    Call SqlLdrExe("C:\LINNER\ControlGemsItem.Txt")
               
                    '********************************************************************************************************************
                    TblConsPedido.MoveNext
                Wend
            End If
            Set TblConsPedido = Nothing
            '********************************************************************************************************************
            Termometro.Visible = False
            '********************************************************************************************************************
            LblMsn = "MARCANDO Pedido PARA CARREGAR NOVAMENTE"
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
            SQL = SQL + " AND  DataPedido <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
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
        SQL = SQL + " WHERE Registro = " + AspTip + Registro + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           MascTip = "########": MascCpo = Registro + 1: Mascara: Registro = MascRet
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
        SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)                      'Registro
        SQL = SQL + MSqlStr(EmpCod) + "," + Chr(13)                                 'Empresa
        SQL = SQL + MSqlStr("7") + "," + Chr(13)                                    'TipoGems
        SQL = SQL + AspTip + "" + AspTip + "," + Chr(13)                            'EmpresaEntrada
        SQL = SQL + MSqlStr(EmpCod) + "," + Chr(13)                                 'Empresa Saida
        MascTip = "##/##/####": MascCpo = TblConsPedido("DataPedido"): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)                                      'Data
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                    'Prazo
        SQL = SQL + AspTip + Fornecedor + AspTip + "," + Chr(13)                    'DocumentoEmitente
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
        '***************************************** PEDIDO ITEM ******************************************************************
        SqlLdrBuf = 1
        For SqlLdrCol = 1 To SqlLdrNome(0, SqlLdrBuf)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Registro") Then SqlLdrCpo = Registro: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Produto") Then SqlLdrCpo = Produto: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Quantidade") Then SqlLdrCpo = MFormat(Quantidade, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Unitario") Then SqlLdrCpo = MFormat(Unitario, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Ipi") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Icms") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("SegFrete") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Desconto") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIpi") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcms") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Reducao") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Custo") Then SqlLdrCpo = MFormat(CustoFinal, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Etiqueta") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Estoque") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("DespAces") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Embalagem") Then SqlLdrCpo = "1": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Sequencia") Then SqlLdrCpo = "000000": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Total") Then SqlLdrCpo = MFormat(Total, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("DescontoRat") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("DescontOper") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("PISBase") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Pis") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CofinsBase") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cofins") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Decreto") Then SqlLdrCpo = Decreto: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            '********************************************************************************************************************
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ICMSST") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            '********************************************************************************************************************
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcmsSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
            If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorIcmsSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol)
        Next SqlLdrCol
       '************************************************************************************************************************
        Return
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
