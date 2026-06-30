VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmVarMovConsGemsPedTra 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Gerador de  Gems de Transferências"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11505
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmVarMovConsGemsPedTra.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6400
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11289
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.Frame Frame1 
         Height          =   6165
         Left            =   100
         TabIndex        =   1
         Top             =   180
         Width           =   11190
         Begin VB.CommandButton CmdOK 
            Caption         =   "&OK"
            Height          =   800
            Left            =   300
            Picture         =   "FrmVarMovConsGemsPedTra.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   5100
            Width           =   5000
         End
         Begin VB.CommandButton CmdCancel 
            Caption         =   "&Cancelar"
            Height          =   800
            Left            =   5800
            Picture         =   "FrmVarMovConsGemsPedTra.frx":1194
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   5100
            Width           =   5000
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   4000
            Left            =   500
            TabIndex        =   2
            Top             =   200
            Width           =   4380
            _Version        =   65536
            _ExtentX        =   7726
            _ExtentY        =   7056
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.TextBox TxtUsuario 
               Alignment       =   2  'Center
               ForeColor       =   &H00000080&
               Height          =   315
               Left            =   360
               MaxLength       =   30
               TabIndex        =   4
               Top             =   3075
               Width           =   3600
            End
            Begin VB.Label LblUsuarioCadastro 
               AutoSize        =   -1  'True
               Caption         =   "Informe o Usuário que irá emitir a Nota Fiscal"
               Height          =   210
               Left            =   540
               TabIndex        =   5
               Top             =   2760
               Width           =   3210
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               Caption         =   "Esta rotina gera   GEMS e       PEDIDOS DE FATURAMENTO        de acordo com a Movimentação de Saídas de Transferências ..."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   945
               Left            =   600
               TabIndex        =   3
               Top             =   500
               Width           =   3195
            End
         End
         Begin Crystal.CrystalReport Imprimir 
            Left            =   5400
            Top             =   5430
            _ExtentX        =   741
            _ExtentY        =   741
            _Version        =   348160
            WindowControlBox=   -1  'True
            WindowMaxButton =   -1  'True
            WindowMinButton =   -1  'True
            WindowState     =   2
            PrintFileLinesPerPage=   60
            WindowShowSearchBtn=   -1  'True
            WindowShowPrintSetupBtn=   -1  'True
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   255
            Left            =   360
            Top             =   4620
            Width           =   10395
            _ExtentX        =   18336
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
            Picture         =   "FrmVarMovConsGemsPedTra.frx":1A5E
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.Image Image1 
            Height          =   4000
            Left            =   7500
            Picture         =   "FrmVarMovConsGemsPedTra.frx":1A7A
            Stretch         =   -1  'True
            Top             =   210
            Width           =   2250
         End
      End
   End
End
Attribute VB_Name = "FrmVarMovConsGemsPedTra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim MsLista As String
Dim RegistroPedido As String
Dim RegistroPedidoGerencial As String
Dim RegistroGems As String
Dim RegistroGemsGerencial As String
Dim Volume As Double
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    If Val(TblWorkEmp("Empresa")) > 50 Then
        MsgBox UCase("Selecione a empresa correta" + Chr(13) + Chr(13) + "    Menor que 50 ..."), vbCritical, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
    Me.Show
    On Error Resume Next
    Open "C:\LinnerUsuarioNota.Txt" For Input As #1
    Line Input #1, WW
    TxtUsuario = WW
    Close #1
    '************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '************************************************************************************************************************
End Sub
Private Sub CmdCancel_Click()
     Unload Me
End Sub
Private Sub CmdOk_Click()
    Screen.MousePointer = vbHourglass
    ImportarPedidos
    Screen.MousePointer = vbHourglass
    ImportarGems
    Screen.MousePointer = 0
    Unload Me
End Sub
Private Sub TxtUsuario_GotFocus()
    On Error Resume Next
    Open "C:\LinnerUsuarioNota.Txt" For Input As #1
    Line Input #1, WW
    TxtUsuario = WW
    Close #1
    If TxtUsuario = "" Then TxtUsuario = UsuarioOracle
    TxtUsuario.SelStart = 0
    TxtUsuario.SelLength = Len(TxtUsuario)
    TxtUsuario.BackColor = &H80000016
End Sub
Private Sub TxtUsuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUsuario_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdOK.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUsuario_LostFocus()
    TxtUsuario.BackColor = &H80000005
    If TxtUsuario = "" Then Exit Sub
    '****************************************************************************************************************************
    SQL = "SELECT * "
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " MnuUsuario " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Usuario = " + AspTip + TxtUsuario + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
        TxtUsuario.SetFocus
    End If
    Set TblCons = Nothing
    On Error Resume Next
    Open "C:\LinnerUsuarioNota.Txt" For Output As #1
    Print #1, TxtUsuario
    Close #1
End Sub
Private Sub ImportarGems()
    MsLista = ""
    Dim AplicacaoCC(999) As String
    Dim AplicacaoVr(999) As Double
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    Dim Prods As String
    Dim AcProduto As String
    '****************************************************************************************************************************
    Empresa01 = TblWorkEmp("Empresa")
    MascTip = "##": MascCpo = TblWorkEmp("Empresa") + 50: Mascara
    Empresa51 = MascRet
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) FROM VarCadConsulta WHERE "
    SQL = SQL + "Empresa IN (" + MSqlStr(Empresa01) + "," + MSqlStr(Empresa51) + ")"
    SQL = SQL + " AND "
    SQL = SQL + "TipoConsulta = " + MSqlStr("2")
    SQL = SQL + " AND "
    SQL = SQL + "GemsOk IS NULL"
    Set TblVarCadConsulta = AbreTabela.SqlSELECT(SQL)
    If TblVarCadConsulta(0) = 0 Then
        Set TblVarCadConsulta = Nothing
        MsgBox "Não existem saídas a serem efetivadas como Gems ...", vbExclamation, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblVarCadConsulta(0)
    Set TblVarCadConsulta = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * "
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VarCadConsulta " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "Empresa IN (" + MSqlStr(Empresa01) + "," + MSqlStr(Empresa51) + ")"
    SQL = SQL + " AND "
    SQL = SQL + " TipoConsulta = " + MSqlStr("2")
    SQL = SQL + " AND "
    SQL = SQL + " GemsOk IS NULL"
    SQL = SQL + " ORDER BY EmpresaDestino, Produto "
    Set TblVarCadConsulta = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Quantidade = 0
    Custo = 0: CustoTotal = 0
    AplicacaoTT = 0: AcEmpresaDestino = ""
    For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
        TblVarCadConsulta.MoveFirst
        While Not (TblVarCadConsulta.EOF)
            Saida = TblVarCadConsulta("Quantidade") * TblVarCadConsulta("Embalagem")
            If Saida <> 0 Then
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                If AcEmpresaDestino <> TblVarCadConsulta("EmpresaDestino") Then
                    '************************************************************************************************************
                    GoSub GeraProduto
                    AcProduto = TblVarCadConsulta("Produto")
                    Quantidade = 0
                    '************************************************************************************************************
                    GoSub GeraAplicacao
                    '************************************************************************************************************
                    GoSub GeraHead
                    '************************************************************************************************************
                    AcEmpresaDestino = TblVarCadConsulta("EmpresaDestino")
                End If
                '****************************************************************************************************************
                If AcProduto <> TblVarCadConsulta("Produto") Then
                    GoSub GeraProduto
                    '************************************************************************************************************
                    Prods = TblVarCadConsulta("Produto")
                    Custo = VerificarCusto("CustoTransferencia", Prods, TblWorkEmp("Empresa"), TblWorkEmp("Data"))
                    '************************************************************************************************************
                    AcProduto = TblVarCadConsulta("Produto")
                    Quantidade = 0: Custo = 0: CustoTotal = 0
                End If
                Quantidade = Quantidade + Saida
                CustoTotal = CustoTotal + Quantidade * Custo
                If Not (IsNull(TblVarCadConsulta("Aplicacao"))) Then
                    For A = 1 To 999
                        AplicacaoTT = AplicacaoTT + CustoTotal
                        If AplicacaoCC(A) = "" Then
                            AplicacaoCC(A) = TblVarCadConsulta("Aplicacao")
                            AplicacaoVr(A) = Custo
                            Exit For
                        End If
                        If AplicacaoCC(A) = TblVarCadConsulta("Aplicacao") Then
                            AplicacaoVr(A) = AplicacaoVr(A) + CustoIndividual
                            Exit For
                        End If
                    Next A
                End If
                '****************************************************************************************************************
                SQL = "UPDATE VarCadConsulta SET"
                SQL = SQL + " GemsOk = " + MSqlStr("X") + ","
                SQL = SQL + " EstGems = " + AspTip + Registro + AspTip
                SQL = SQL + " WHERE "
                SQL = SQL + " Registro = " + AspTip + TblVarCadConsulta("Registro") + AspTip
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
            TblVarCadConsulta.MoveNext
        Wend
        '************************************************************************************************************************
        GoSub GeraProduto
        AcProduto = ""
        Quantidade = 0
        CustoTotal = 0
        '************************************************************************************************************************
        GoSub GeraAplicacao
        '************************************************************************************************************************
        Termometro.Value = Termometro.Max
        Set TblVarCadConsulta = Nothing
        Me.Hide
        MsgBox MsLista, , "GERADO GEMS ..."
        Unload Me
        Exit Sub
GeraHead:
        '************************************************************************************************************************
        '***************************************** HEAD GEMS ********************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        Arquivo.BeginTrans
        '************************************************************************************************************************
        TipoGems = "2"
        MascTip = "##": MascCpo = TblVarCadConsulta("EmpresaDestino"): Mascara: EmpresaEntrada = MascRet
        MascTip = "##": MascCpo = TblVarCadConsulta("Empresa"): Mascara: EmpresaSaida = MascRet
        Pedido = ""
        Data = TblVarCadConsulta("Data")
        DocumentoEspecie = "NF"
        If TblVarCadConsulta("EmpresaDestino") > "50" Then DocumentoEspecie = "RQ"
        DocumentoSerie = ""
        DocumentoData = TblVarCadConsulta("Data")
        '************************************************************************************************************************
        SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + AspTip + EmpresaEntrada + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        CnpjEmp = TblCons("Cnpj")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "SELECT D.Codigo AS Codigo ,Cep.Uf AS Uf FROM CadFornecedor D,Cep  WHERE D.Cep=Cep.Codigo AND D.CnpjCpf = " + AspTip + CnpjEmp + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        DocumentoEmitente = TblCons("Codigo")
        DestinatarioUF = TblCons("UF")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "SELECT CadEmpresa.Codigo AS Codigo ,Cep.Uf AS Uf FROM CadEmpresa,Cep  WHERE CadEmpresa.Cep=Cep.Codigo AND CadEmpresa.Codigo = " + AspTip + TblVarCadConsulta("Empresa") + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        EmitenteUF = TblCons("UF")
        Set TblCons = Nothing
        '************************************************************************************************************************
        Prazo = ""
        TipoMovimento = TblVarCadConsulta("TipoMovimento")
        '************************************************************************************************************************
        SQL = "SELECT Cfop FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TipoMovimento)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If EmitenteUF = DestinatarioUF Then
            Cfop = "1" + Mid(TblCons("Cfop"), 2)
        Else
            Cfop = "2" + Mid(TblCons("Cfop"), 2)
        End If
        Set TblCons = Nothing
        If TblVarCadConsulta("EmpresaDestino") > "50" Then Cfop = "0000"
        '************************************************************************************************************************
        Ipi = ""
        Icms = ""
        SegFrete = ""
        Desconto = ""
        BaseIpi = ""
        BaseIcms = ""
        ValorContabil = ""
        ValorTotal = ""
        If EmpresaSaida <= "50" Then
            Observacao = "GERADO BASE SAIDAS COLETOR DE BARRAS-PEDIDO:" + RegistroPedido
        Else
            Observacao = "GERADO BASE SAIDAS COLETOR DE BARRAS-PEDIDO:" + RegistroPedidoGerencial
        End If
        FreteItem = ""
        FreteAliquota = ""
        DescontoItem = ""
        UsuarioCadastro = TxtUsuario
        '************************************************************************************************************************
        SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
        SQL = SQL + " WHERE Empresa = " + AspTip + EmpresaSaida + AspTip
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblEstGems("Registro")) Then
            Registro = EmpresaSaida + "000001"
        Else
            Registro = CStr(Val(TblEstGems("Registro")) + 1)
        End If
        MascTip = "################": MascCpo = Registro: Mascara: Registro = MascRet
        '************************************************************************************************************************
        If EmpresaSaida <= "50" Then
           RegistroGems = Registro
        Else
           RegistroGemsGerencial = Registro
        End If
        '************************************************************************************************************************
        Documento = Right(Registro, 6)
        '************************************************************************************************************************
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "################"
        '***************************************** CADASTRO 1 *******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        '***************************************** CONTABIL 2 *******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Documento: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "CFOP": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "A4"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
        '***************************************** PRODUTO 3 ********************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "999#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '***************************************** APLICACAO 4 ******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        '***************************************** PAGAR 5 **********************************************************************
        '***************************************** FISCAIS 6 ********************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        Mult = False
10
        SQL = "SELECT * FROM EstGems WHERE Registro = " + AspTip + Registro + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            Registro = CStr(Val(Registro) + 1)
            MascTip = "################": MascCpo = Registro: Mascara: Registro = MascRet
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO EstGems(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** AJUSTANDO O NUMERO DO REGISTRO DA GEMS NO PEDIDO *****************************
        '************************************************************************************************************************
        SQL = "UPDATE VendaPedido SET"
        SQL = SQL + " Observacao =  " + MSqlStr("GERADO BASE SAIDAS COLETOR DE BARRAS-GEMS:" + RegistroGems)
        SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroPedido)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE VendaPedido SET"
        SQL = SQL + " Observacao =  " + MSqlStr("GERADO BASE SAIDAS COLETOR DE BARRAS-GEMS:" + RegistroGemsGerencial)
        SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroPedidoGerencial)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        MsLista = MsLista + "         " + Registro + Chr(13)
        '************************************************************************************************************************
        Arquivo.CommitTrans
        '************************************************************************************************************************
        Return
GeraProduto:
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
        If Quantidade = 0 Then Return
        '************************************************************************************************************************
        SQL = "SELECT CustoTransferencia, Decreto,Situacao  "
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " CadProduto " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Codigo = " + AspTip + AcProduto + AspTip
        Set TblConsProduto = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Custo = VerificarCusto("CustoTransferencia", AcProduto, TblWorkEmp("Empresa"), TblWorkEmp("Data"))
        '************************************************************************************************************************
        Decreto = TblConsProduto("Decreto")
        Situacao = TblConsProduto("Situacao")
        Set TblConsProduto = Nothing
        '************************************************************************************************************************
        If Cfop <> "0000" Then
            SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(Situacao)
            Set TblConsLivSTributaria = AbreTabela.SqlSELECT(SQL)
            TipoSTrib = TblConsLivSTributaria("Tipo")
            If TipoSTrib <> "ST" Then
                Chave = Decreto + "-" + DestinatarioUF + "-" + Cfop
            Else
                If Right(Cfop, 3) = "102" Then
                    Chave = Decreto + "-" + DestinatarioUF + "-" + Left(Cfop, 1) + "403"
                Else
                    Chave = Decreto + "-" + DestinatarioUF + "-" + Left(Cfop, 1) + "409"
                End If
            End If
            '********************************************************************************************************************
            SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
            If TblConsDecreto.EOF Then
                MsgBox "Não existe a CHAVE " + Chave + " no Departamentos Fiscais/Decretos", vbCritical, "Atenção !!!"
                Ipi = 0
                Icms = 0
                BasedeCalculoIcms = 0
                BasedeCalculoIpi = 0
                Reducao = 0
            Else
                Ipi = TblConsDecreto("IpiAliquota")
                Icms = TblConsDecreto("IcmsAliquota")
                BasedeCalculoIcms = TblConsDecreto("IcmsBase")
                BasedeCalculoIpi = TblConsDecreto("IpiBase")
                Reducao = 100 - BasedeCalculoIcms
            End If
            Set TblConsDecreto = Nothing
        Else
            Ipi = 0
            Icms = 0
            BasedeCalculoIcms = 0
            BasedeCalculoIpi = 0
            Reducao = 0
        End If
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGemsItem(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Embalagem," + Chr(13)
        SQL = SQL + " Quantidade," + Chr(13)
        SQL = SQL + " Unitario," + Chr(13)
        SQL = SQL + " Total," + Chr(13)
        SQL = SQL + " Ipi," + Chr(13)
        SQL = SQL + " Icms," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " DespAces," + Chr(13)
        SQL = SQL + " Desconto," + Chr(13)
        SQL = SQL + " BaseIPI," + Chr(13)
        SQL = SQL + " BaseICMS," + Chr(13)
        SQL = SQL + " Reducao," + Chr(13)
        SQL = SQL + " Custo," + Chr(13)
        SQL = SQL + " Etiqueta," + Chr(13)
        SQL = SQL + " Estoque)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)                                                                    'REGISTRO
        SQL = SQL + AspTip + AcProduto + AspTip + "," + Chr(13)                                                                   'PRODUTO
        SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                                    'EMBALAGEM
        SQL = SQL + MFormat(Quantidade, "99999999#.###") + "," + Chr(13)                                                          'QUANTIDADE
        '*************************************************************************************************************************
        Custo = Int(Custo * 100 + 0.5) / 100
        Total = Int(Quantidade * Custo * 100 + 0.5)
        Medio = Int(Total / Quantidade)
        Total = Quantidade * Medio / 100
        '*************************************************************************************************************************
        MascTip = "99999999#.####": MascCpo = Custo: Mascara                                                                      'UNITARIO
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = Total: Mascara                                                                      'TOTAL
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = Ipi: Mascara                                                                        'IPI
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = Icms: Mascara                                                                       'ICMS
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara                                                                        'SEGFRETE
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara                                                                        'DESPACES
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara                                                                        'DESCONTO
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = Total * BasedeCalculoIpi / 100: Mascara                                             'BASEIPI
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = Total * BasedeCalculoIcms / 100: Mascara                                            'BASEICMS
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999#.####": MascCpo = Reducao: Mascara                                                                       'REDUCAO
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = MVal(Custo): Mascara                                                                 'CUSTO
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        SQL = SQL + "NULL" + "," + Chr(13)                                                                                        'ETIQUETA
        SQL = SQL + "NULL" + ")"                                                                                                  'ESTOQUE
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Return
GeraAplicacao:
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        If AplicacaoTT = 0 Then Return
        For A = 1 To 999
            If AplicacaoVr(A) <> 0 Then
                CCusto = AplicacaoCC(A)
                Set TblCons = Nothing
                SQL = " INSERT INTO EstGemsAplicacao(" + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " CCusto ," + Chr(13)
                SQL = SQL + " Valor ," + Chr(13)
                SQL = SQL + " Fator ," + Chr(13)
                SQL = SQL + " Percentual)" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
                SQL = SQL + AspTip + CCusto + AspTip + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = AplicacaoVr(A): Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = AplicacaoVr(A) / AplicacaoTT * 100: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                SQL = SQL + MSqlStr(MascRet) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        Next A
        AplicacaoTT = 0
        For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
            '********************************************************************************************************************
            Return
End Sub
Private Sub ImportarPedidos()
    MsLista = ""
    Dim AplicacaoCC(999) As String
    Dim AplicacaoVr(999) As Double
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    Dim AcProduto As String
    '****************************************************************************************************************************
    Empresa01 = TblWorkEmp("Empresa")
    MascTip = "##": MascCpo = TblWorkEmp("Empresa") + 50: Mascara
    Empresa51 = MascRet
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) FROM VarCadConsulta WHERE "
    SQL = SQL + "Empresa IN (" + MSqlStr(Empresa01) + "," + MSqlStr(Empresa51) + ")"
    SQL = SQL + " AND "
    SQL = SQL + "TipoConsulta = " + MSqlStr("2")
    SQL = SQL + " AND "
    SQL = SQL + "PedidoOk IS NULL"
    Set TblVarCadConsulta = AbreTabela.SqlSELECT(SQL)
    If TblVarCadConsulta(0) = 0 Then
        Set TblVarCadConsulta = Nothing
        MsgBox "Não existem saídas a serem efetivadas como Pedidos  ...", vbExclamation, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblVarCadConsulta(0)
    Set TblVarCadConsulta = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * "
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VarCadConsulta " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "Empresa IN (" + MSqlStr(Empresa01) + "," + MSqlStr(Empresa51) + ")"
    SQL = SQL + " AND "
    SQL = SQL + " TipoConsulta = " + MSqlStr("2")
    SQL = SQL + " AND "
    SQL = SQL + "PedidoOk IS NULL"
    SQL = SQL + " ORDER BY EmpresaDestino, Produto "
    Set TblVarCadConsulta = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Quantidade = 0
    Custo = 0: CustoTotal = 0
    '****************************************************************************************************************************
    TblVarCadConsulta.MoveFirst
    While Not (TblVarCadConsulta.EOF)
        Saida = TblVarCadConsulta("Quantidade") * TblVarCadConsulta("Embalagem")
        If Saida <> 0 Then
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            If AcEmpresaDestino <> TblVarCadConsulta("EmpresaDestino") Then
                '****************************************************************************************************************
                GoSub GeraProduto
                '****************************************************************************************************************
                AcProduto = TblVarCadConsulta("Produto")
                Quantidade = 0
                '****************************************************************************************************************
                GoSub GeraHead
                '****************************************************************************************************************
                AcEmpresaDestino = TblVarCadConsulta("EmpresaDestino")
            End If
            '********************************************************************************************************************
            If AcProduto <> TblVarCadConsulta("Produto") Then
                GoSub GeraProduto
                '****************************************************************************************************************
                AcProduto = TblVarCadConsulta("Produto")
                Quantidade = 0: Custo = 0: CustoTotal = 0
                '****************************************************************************************************************
            End If
            Quantidade = Quantidade + Saida
            CustoTotal = CustoTotal + Quantidade * Custo
            '********************************************************************************************************************
            SQL = "UPDATE VarCadConsulta SET"
            SQL = SQL + " PedidoOk = " + MSqlStr("X") + ", "
            SQL = SQL + " VendaPedido = " + AspTip + Registro + AspTip
            SQL = SQL + " WHERE "
            SQL = SQL + " Registro = " + AspTip + TblVarCadConsulta("Registro") + AspTip
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        TblVarCadConsulta.MoveNext
    Wend
    '****************************************************************************************************************************
    GoSub GeraProduto
    AcProduto = ""
    Quantidade = 0
    CustoTotal = 0
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    Set TblVarCadConsulta = Nothing
    Me.Hide
    MsgBox MsLista, , "GERADO PEDIDOS ..."
    Me.Show: DoEvents
    Exit Sub
GeraHead:
    '****************************************************************************************************************************
    '********************************************* HEAD PEDIDO ******************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Data = TblVarCadConsulta("Data")
    DataMovimento = TblVarCadConsulta("Data")
    EntSai = "S"
    Empresa = TblVarCadConsulta("Empresa")
    EmitidoOk = ""
    Serie = ""
    Nota = ""
    Destinatario = TblVarCadConsulta("Fornecedor")
    '****************************************************************************************************************************
    Data = TblVarCadConsulta("Data")
    DataMovimento = TblVarCadConsulta("Data")
    EntSai = "S"
    Empresa = TblVarCadConsulta("Empresa")
    EmitidoOk = ""
    Serie = ""
    Nota = ""
    Destinatario = TblVarCadConsulta("Fornecedor")
    '****************************************************************************************************************************
    SQL = "SELECT CadEmpresa.Cnpj AS Cnpj, CadEmpresa.Codigo AS Codigo ,Cep.Uf AS Uf FROM CadEmpresa,Cep  WHERE CadEmpresa.Cep=Cep.Codigo AND CadEmpresa.Codigo = " + AspTip + TblVarCadConsulta("Empresa") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    EmitenteUF = TblCons("UF")
    CnpjEmp = TblCons("Cnpj")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT CadEmpresa.Cnpj AS Cnpj, CadEmpresa.Codigo AS Codigo ,Cep.Uf AS Uf FROM CadEmpresa,Cep  WHERE CadEmpresa.Cep=Cep.Codigo AND CadEmpresa.Codigo = " + AspTip + TblVarCadConsulta("EmpresaDestino") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CnpjEmpDest = TblCons("Cnpj")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT D.Codigo AS Codigo ,Cep.Uf AS Uf FROM " + TabelaDestinatario + " D,Cep  WHERE D.Cep=Cep.Codigo AND D.CnpjCpf = " + AspTip + CnpjEmpDest + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Transportador = "00000-0/000"
    Destinatario = TblCons("Codigo")
    DestinatarioUF = TblCons("UF")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Placa = ""
    Frete = "1"
    Associado = "0000"
    Prazo = ""
    Ipi = 0
    Icms = 0
    IcmsSt = 0
    SegFrete = 0
    Desconto = 0
    BaseIpi = 0
    BaseIcms = 0
    BaseIcmsSt = 0
    ValorContabil = 0
    ValorTotal = 0
    PesoLiquido = 0
    PesoBruto = 0
    Volume = 0
    TipoMovimento = "813"
    '****************************************************************************************************************************
    Prazo = ""
    TipoMovimento = TblVarCadConsulta("TipoMovimento")
    '****************************************************************************************************************************
    SQL = "SELECT Cfop FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If EmitenteUF = DestinatarioUF Then
        Cfop = "5" + Mid(TblCons("Cfop"), 2)
    Else
        Cfop = "6" + Mid(TblCons("Cfop"), 2)
    End If
    Set TblCons = Nothing
    If TblVarCadConsulta("EmpresaDestino") > "50" Then Cfop = "0000"
    '****************************************************************************************************************************
    UsuarioCadastro = TxtUsuario
    FreteItem = ""
    DescontoItem = ""
    Observacao = "GERADO BASE SAIDAS COLETOR DE BARRAS"
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM VendaPedido"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaPedido("Registro")) Then
        Registro = Empresa + "000001"
    Else
        Registro = CStr(Val(TblVendaPedido("Registro")) + 1)
    End If
    MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
    '****************************************************************************************************************************
    If Empresa <= "50" Then
        RegistroPedido = Registro
    Else
        RegistroPedidoGerencial = Registro
    End If
    '****************************************************************************************************************************
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
    '********************************************* CADASTRO 1 *******************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "DataPedido": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataMovimento": CpoTxt(NCpo) = DataMovimento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "EntSai": CpoTxt(NCpo) = EntSai: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmitidoOk": CpoTxt(NCpo) = EmitidoOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = Serie: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nota": CpoTxt(NCpo) = Nota: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Destinatario": CpoTxt(NCpo) = Destinatario: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Transportador": CpoTxt(NCpo) = Transportador: CpoMas(NCpo) = "#####-#/###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Placa": CpoTxt(NCpo) = Placa: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Frete": CpoTxt(NCpo) = Frete: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = Associado: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsST": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsST": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "PesoLiquido": CpoTxt(NCpo) = PesoLiquido: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "PesoBruto": CpoTxt(NCpo) = PesoBruto: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Volume": CpoTxt(NCpo) = Volume: CpoMas(NCpo) = "99999999#"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Condicao": CpoTxt(NCpo) = "01": CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "99#.###"
    '********************************************* PRODUTO 2 ********************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
    '********************************************* PARCELA 3 ********************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "GemsOk": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
    '****************************************************************************************************************************
    '********************************************* MULTIUSUARIO *****************************************************************
    Mult = False
10
    SQL = "SELECT * FROM VendaPedido WHERE Registro = " + AspTip + Registro + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Mult = True
        Registro = CStr(Val(Registro) + 1)
        MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
        GoTo 10
    End If
    Set TblCons = Nothing
    SQL = "INSERT INTO VendaPedido(" + Chr(13)
    CpoOk = False
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If CpoOk = True Then SQL = SQL + " , " + Chr(13)
            CpoOk = True
            SQL = SQL + Cpo(A)
        End If
    Next A
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + "VALUES( " + Chr(13)
    CpoOk = False
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If CpoOk = True Then SQL = SQL + " , " + Chr(13)
            CpoOk = True
            If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                CpoDad = AspTip + Trim(MascRet) + AspTip
                SQL = SQL + CpoDad
            End If
            If Left(CpoMas(A), 1) = "A" Then
                CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                CpoDad = AspTip + CpoTxt(A) + AspTip
                SQL = SQL + CpoDad
            End If
            If CpoMas(A) = "##/##/####" Then
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                CpoDad = MascRetSql
                SQL = SQL + CpoDad
            End If
        End If
    Next A
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    MsLista = MsLista + "         " + Registro + Chr(13)
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Return
GeraProduto:
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    If Quantidade = 0 Then Return
    SQL = "SELECT Nome,Unidade, Situacao, Reposicao, CustoFinal , CustoTransferencia, Ipi, Icm, Departamento,Decreto FROM CadProduto WHERE Codigo = " + AspTip + AcProduto + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Nome = TblCons("Nome")
    Unidade = TblCons("Unidade")
    STributaria = TblCons("Situacao")
    '****************************************************************************************************************************
    Custo = VerificarCusto("CustoTransferencia", AcProduto, TblWorkEmp("Empresa"), TblWorkEmp("Data"))
    '****************************************************************************************************************************
    Departamento = TblCons("Departamento")
    Decreto = TblCons("Decreto")
    Situacao = TblCons("Situacao")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If Cfop <> "0000" Then
        SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(Situacao)
        Set TblConsLivSTributaria = AbreTabela.SqlSELECT(SQL)
        TipoSTrib = TblConsLivSTributaria("Tipo")
        If TipoSTrib <> "ST" Then
            Chave = Decreto + "-" + DestinatarioUF + "-" + Cfop
        Else
            If Right(Cfop, 3) = "152" Then
                Chave = Decreto + "-" + DestinatarioUF + "-" + Left(Cfop, 1) + "409"
            Else
                Chave = Decreto + "-" + DestinatarioUF + "-" + Left(Cfop, 1) + "411"
            End If
        End If
        '************************************************************************************************************************
        SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
        Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
        If TblConsDecreto.EOF Then
            Ms = AcProduto + " " + Nome + Chr(13) + Chr(13)
            Ms = Ms + "Não existe a CHAVE " + Chave + Chr(13) + Chr(13)
            Ms = Ms + " no Departamentos Fiscais/Decretos"
            MsgBox Ms, vbCritical, "Atenção !!!"
            Ipi = 0
            Icms = 0
            BasedeCalculoIcms = 0
            BasedeCalculoIpi = 0
            Reducao = 0
        Else
            Ipi = TblConsDecreto("IpiAliquota")
            Icms = TblConsDecreto("IcmsAliquota")
            BasedeCalculoIcms = TblConsDecreto("IcmsBase")
            BasedeCalculoIpi = TblConsDecreto("IpiBase")
            Reducao = 100 - BasedeCalculoIcms
        End If
        Set TblConsDecreto = Nothing
    Else
        Ipi = 0
        Icms = 0
        BasedeCalculoIcms = 0
        BasedeCalculoIpi = 0
        Reducao = 0
    End If
    '****************************************************************************************************************************
    Custo = Int(Custo * 100 + 0.5) / 100
    Total = Int(Quantidade * Custo * 100 + 0.5)
    Medio = Int(Total / Quantidade)
    Total = Quantidade * Medio / 100
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaPedidoItem(" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " Nome," + Chr(13)
    SQL = SQL + " Unidade," + Chr(13)
    SQL = SQL + " Quantidade," + Chr(13)
    SQL = SQL + " Unitario," + Chr(13)
    SQL = SQL + " Total," + Chr(13)
    SQL = SQL + " Ipi," + Chr(13)
    SQL = SQL + " Icms," + Chr(13)
    SQL = SQL + " SegFrete," + Chr(13)
    SQL = SQL + " Desconto," + Chr(13)
    SQL = SQL + " BaseIpi," + Chr(13)
    SQL = SQL + " BaseIcms," + Chr(13)
    SQL = SQL + " Reducao," + Chr(13)
    SQL = SQL + " Volume," + Chr(13)
    SQL = SQL + " Custo," + Chr(13)
    SQL = SQL + " Pedido)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)                                                                        'REGISTRO
    SQL = SQL + AspTip + AcProduto + AspTip + "," + Chr(13)                                                                       'PRODUTO
    SQL = SQL + AspTip + Nome + AspTip + "," + Chr(13)                                                                            'NOME
    SQL = SQL + AspTip + Unidade + AspTip + "," + Chr(13)                                                                         'UNIDADE
    MascTip = "99999999#.###": MascCpo = Quantidade: Mascara                                                                      'QUANTIDADE
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Custo: Mascara                                                                          'UNITARIO
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Total: Mascara                                                                          'TOTAL
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Ipi: Mascara                                                                            'IPI
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Icms: Mascara                                                                           'ICMS
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara                                                                            'SEGFRETE
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara                                                                            'DESCONTO
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Total * BasedeCalculoIpi / 100: Mascara                                                 'BASEIPI
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Total * BasedeCalculoIcms / 100: Mascara                                                'BASEICMS
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Reducao: Mascara                                                                        'REDUCAO
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999#.####": MascCpo = "0": Mascara                                                                               'VOLUME
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.###": MascCpo = Custo: Mascara                                                                           'CUSTO
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    SQL = SQL + "NULL" + ")"                                                                                                      'PEDIDO
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Return
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    Transfer = "CalcularConferir"
    On Error Resume Next
    FrmEstGems.Show
End Sub
