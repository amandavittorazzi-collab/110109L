VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmVarMovConsGemsDesp 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Gerador de  Gems de Saidas de Despesas"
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
   Icon            =   "FrmVarMovConsGemsDesp.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6405
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11298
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
         Begin VB.CommandButton CmdCancel 
            Caption         =   "&Cancelar"
            Height          =   800
            Left            =   5800
            Picture         =   "FrmVarMovConsGemsDesp.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   5100
            Width           =   5000
         End
         Begin VB.CommandButton CmdOK 
            Caption         =   "&OK"
            Height          =   800
            Left            =   300
            Picture         =   "FrmVarMovConsGemsDesp.frx":1194
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   5100
            Width           =   5000
         End
         Begin Crystal.CrystalReport Imprimir 
            Left            =   5400
            Top             =   5460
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
               Left            =   255
               MaxLength       =   30
               TabIndex        =   5
               Top             =   3105
               Width           =   3600
            End
            Begin VB.Label LblUsuarioCadastro 
               AutoSize        =   -1  'True
               Caption         =   "Informe o Usuário que Responável :"
               Height          =   210
               Left            =   255
               TabIndex        =   4
               Top             =   2850
               Width           =   2580
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               Caption         =   "Esta rotina gera  GEMS de acordo com a Movimentação de Saídas de Despesas  ..."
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
               Left            =   540
               TabIndex        =   3
               Top             =   500
               Width           =   3195
            End
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   255
            Left            =   360
            Top             =   4560
            Visible         =   0   'False
            Width           =   10455
            _ExtentX        =   18441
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
            Picture         =   "FrmVarMovConsGemsDesp.frx":1A5E
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.Image Image1 
            Height          =   4000
            Left            =   7500
            Picture         =   "FrmVarMovConsGemsDesp.frx":1A7A
            Stretch         =   -1  'True
            Top             =   210
            Width           =   2250
         End
      End
   End
End
Attribute VB_Name = "FrmVarMovConsGemsDesp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim MsLista As String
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
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdOk_Click()
    MsLista = ""
    Dim AplicacaoCC(9999) As String
    Dim AplicacaoVr(9999) As Double
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Dim CustoIndividual As Double
    '****************************************************************************************************************************
    Empresa01 = TblWorkEmp("Empresa")
    MascTip = "##": MascCpo = TblWorkEmp("Empresa") + 50: Mascara
    Empresa51 = MascRet
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) FROM VarCadConsulta"
    SQL = SQL + " WHERE Empresa IN (" + MSqlStr(Empresa01) + "," + MSqlStr(Empresa51) + ")"
    SQL = SQL + " AND   TipoConsulta = " + MSqlStr("3")
    SQL = SQL + " AND   GemsOk IS NULL"
    Set TblVarCadConsulta = AbreTabela.SqlSELECT(SQL)
    If TblVarCadConsulta(0) = 0 Then
        Set TblVarCadConsulta = Nothing
        MsgBox "Não existem saídas a serem efetivadas ...", vbExclamation, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblVarCadConsulta(0)
    Set TblVarCadConsulta = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT *  FROM " + Chr(13)
    SQL = SQL + " VarCadConsulta " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa IN (" + MSqlStr(Empresa01) + "," + MSqlStr(Empresa51) + ")"
    SQL = SQL + " AND "
    SQL = SQL + " TipoConsulta = " + MSqlStr("3")
    SQL = SQL + " AND "
    SQL = SQL + " GemsOk IS NULL"
    SQL = SQL + " ORDER BY TipoMovimento, Produto "
    Set TblVarCadConsulta = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    AcTipo = ""
    '************************************************************************************************************************
    Quantidade = 0: Custo = 0: Total = 0
    '****************************************************************************************************************
    For A = 1 To 9999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
    '****************************************************************************************************************
    Arquivo.BeginTrans
    '************************************************************************************************************************
    TblVarCadConsulta.MoveFirst
    While Not (TblVarCadConsulta.EOF)
        Aplicacao = MFormat(TblVarCadConsulta("Aplicacao"), "#####")
        Saida = TblVarCadConsulta("Quantidade") * TblVarCadConsulta("Embalagem")
        CustoIndividual = MVal(TblVarCadConsulta("Custo"))
        If CustoIndividual = 0 Then CustoIndividual = VerificarCusto("CustoFinal", TblVarCadConsulta("Produto"), TblWorkEmp("Empresa"), TblVarCadConsulta("Data"))
        If Saida <> 0 Then
            '****************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '****************************************************************************************************************
            If AcTipo <> TblVarCadConsulta("TipoMovimento") Then
                GoSub GeraProduto
                AcProduto = TblVarCadConsulta("Produto")
                Quantidade = 0: Custo = 0
                '****************************************************************************************************************
                GoSub GeraAplicacao
                '****************************************************************************************************************
                GoSub GeraHead
                AcTipo = TblVarCadConsulta("TipoMovimento")
                '****************************************************************************************************************
                For A = 1 To 9999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
                '****************************************************************************************************************
                Total = 0
            End If
            '****************************************************************************************************************
            If AcProduto <> TblVarCadConsulta("Produto") Then
                GoSub GeraProduto
                AcProduto = TblVarCadConsulta("Produto")
                Quantidade = 0: Custo = 0
            End If
            '****************************************************************************************************************
            Quantidade = Quantidade + Saida
            Custo = Custo + Saida * CustoIndividual
            '************************************************************************************************************************
            SQL = "SELECT DECODE(L.Tipo,'TR',C.TmTr,DECODE(L.Tipo,'IS',C.TmIs,C.TmOu)) AS TipoMovimento" + Chr(13)
            SQL = SQL + " FROM  CadProduto P,CadProdutoClasse C,LivSTributaria L" + Chr(13)
            SQL = SQL + " WHERE P.Classe = C.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Situacao = L.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Codigo = " + MSqlStr(TblVarCadConsulta("Produto"))
            Set TblConsTip = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsTip.EOF) Then
               TpMv = TblConsTip("TipoMovimento")
            Else
               TpMv = AcTipo
            End If
            Set TblConsTip = Nothing
            '************************************************************************************************************************
            For A = 1 To 9999
                If AplicacaoCC(A) = "" Then
                    AplicacaoCC(A) = TpMv + Aplicacao
                    AplicacaoVr(A) = Saida * CustoIndividual
                    Exit For
                End If
                If AplicacaoCC(A) = TpMv + Aplicacao Then
                    AplicacaoVr(A) = AplicacaoVr(A) + Saida * CustoIndividual
                    Exit For
                End If
            Next A
            '****************************************************************************************************************
            Total = Total + Saida * CustoIndividual
            '****************************************************************************************************************
            SQL = "UPDATE VarCadConsulta SET"
            SQL = SQL + " GemsOk = " + MSqlStr("X")
            SQL = SQL + " WHERE "
            SQL = SQL + " Registro = " + AspTip + TblVarCadConsulta("Registro") + AspTip
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************
        End If
        TblVarCadConsulta.MoveNext
    Wend
    '************************************************************************************************************************
    GoSub GeraProduto
    '************************************************************************************************************************
    GoSub GeraAplicacao
    '************************************************************************************************************************
    Termometro.Value = Termometro.Max
    Set TblVarCadConsulta = Nothing
    '************************************************************************************************************************
    Arquivo.CommitTrans
    '************************************************************************************************************************
    Me.Hide
    MsgBox MsLista, , "GERADO GEMS ..."
    Unload Me
    Exit Sub
GeraHead:
        '************************************************************************************************************************
        '***************************************** HEAD GEMS ********************************************************************
        '************************************************************************************************************************
        TipoGems = "4"
        EmpresaEntrada = ""
        MascTip = "##": MascCpo = TblVarCadConsulta("Empresa"): Mascara: EmpresaSaida = MascRet
        Pedido = ""
        Data = TblVarCadConsulta("Data")
        DocumentoEspecie = "RQ"
        DocumentoSerie = ""
        DocumentoData = TblVarCadConsulta("Data")
        DocumentoEmitente = ""
        Prazo = ""
        TipoMovimento = TblVarCadConsulta("TipoMovimento")
        Cfop = "0000"
        Ipi = ""
        Icms = ""
        SegFrete = ""
        Desconto = ""
        BaseIpi = ""
        BaseIcms = ""
        ValorContabil = ""
        ValorTotal = ""
        Observacao = "GERADO BASE SAIDAS COLETOR DE BARRAS"
        UsuarioCadatro = UsuarioOracle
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
        MsLista = MsLista + "         " + Registro + Chr(13)
        '************************************************************************************************************************
        Return
GeraProduto:
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
        If Quantidade = 0 Then Return
        '************************************************************************************************************************
        SQL = " INSERT INTO EstGemsItem(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Embalagem," + Chr(13)
        SQL = SQL + " Quantidade," + Chr(13)
        SQL = SQL + " Unitario," + Chr(13)
        SQL = SQL + " Total," + Chr(13)
        SQL = SQL + " IPI," + Chr(13)
        SQL = SQL + " ICMS," + Chr(13)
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
        SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + AcProduto + AspTip + "," + Chr(13)
        SQL = SQL + MSqlNum(1) + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = Quantidade: Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = MVal(Custo / Quantidade): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = MVal(Custo): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = MVal(Custo): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        SQL = SQL + "NULL" + "," + Chr(13)
        SQL = SQL + "NULL" + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Return
GeraAplicacao:
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        If MVal(Total) = 0 Then Return
        For A = 1 To 9999
            If AplicacaoVr(A) <> 0 Then
                TpMov = Left(AplicacaoCC(A), 3)
                CCusto = Right(AplicacaoCC(A), 5)
                Set TblCons = Nothing
                SQL = " INSERT INTO EstGemsAplicacao(" + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " TipoMovimento ," + Chr(13)
                SQL = SQL + " CCusto ," + Chr(13)
                SQL = SQL + " Valor ," + Chr(13)
                SQL = SQL + " Fator ," + Chr(13)
                SQL = SQL + " Percentual)" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
                SQL = SQL + AspTip + TpMov + AspTip + "," + Chr(13)
                SQL = SQL + AspTip + CCusto + AspTip + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = AplicacaoVr(A): Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                MascTip = "99999999#.#####": MascCpo = AplicacaoVr(A) / Total * 100: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                SQL = SQL + MSqlStr(MascRet) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        Next A
      
        Return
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
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
