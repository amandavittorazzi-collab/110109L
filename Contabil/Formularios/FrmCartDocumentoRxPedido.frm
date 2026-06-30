VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmCartDocumentoRxPedido 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Efetivação dos Pedidos (NF e ND)  a Receber"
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
   Icon            =   "FrmCartDocumentoRxPedido.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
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
      Width           =   11370
      _Version        =   65536
      _ExtentX        =   20055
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
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   1020
         Left            =   150
         Picture         =   "FrmCartDocumentoRxPedido.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   5280
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   1020
         Left            =   6180
         Picture         =   "FrmCartDocumentoRxPedido.frx":12B4
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5280
         Width           =   5000
      End
      Begin VB.Frame FraData 
         Height          =   2445
         Left            =   150
         TabIndex        =   2
         Top             =   2280
         Width           =   5505
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1740
            Left            =   3240
            TabIndex        =   7
            Top             =   420
            Width           =   1545
         End
         Begin VB.TextBox TxtData 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1500
            MaxLength       =   10
            TabIndex        =   6
            Top             =   1230
            Width           =   1140
         End
         Begin VB.TextBox TxtEmpresa 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2300
            MaxLength       =   2
            TabIndex        =   4
            Top             =   900
            Width           =   350
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "A EFETIVAR"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3240
            TabIndex        =   8
            Top             =   240
            Width           =   1545
         End
         Begin VB.Label LblPagamentodata 
            AutoSize        =   -1  'True
            Caption         =   "&Data Entrada :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   330
            TabIndex        =   5
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label LblEmpresa 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   330
            TabIndex        =   3
            Top             =   990
            Width           =   825
         End
      End
      Begin Threed.SSFrame FraCod 
         Height          =   1965
         Left            =   150
         TabIndex        =   1
         Top             =   210
         Width           =   5505
         _Version        =   65536
         _ExtentX        =   9710
         _ExtentY        =   3466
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
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            Caption         =   "Importação de Documentos PEDIDOS DE VENDAS     "
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   20.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   1530
            Left            =   480
            TabIndex        =   9
            Top             =   210
            Width           =   4410
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5280
         Top             =   5760
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   195
         Left            =   150
         Top             =   4920
         Visible         =   0   'False
         Width           =   10995
         _ExtentX        =   19394
         _ExtentY        =   344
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
         Picture         =   "FrmCartDocumentoRxPedido.frx":15BE
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3825
         Left            =   6500
         Picture         =   "FrmCartDocumentoRxPedido.frx":15DA
         Stretch         =   -1  'True
         Top             =   450
         Width           =   4245
      End
   End
End
Attribute VB_Name = "FrmCartDocumentoRxPedido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Titulo As String
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    CargaLista
    On Error Resume Next: Transfer = "APENAS CALCULO": FrmVendaStatus.Show: On Error GoTo 0
    TxtEmpresa.SetFocus
End Sub
Private Sub CargaLista()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT VendaPedido.Empresa AS Emp , VendaPedido.DataPedido AS Dat FROM VendaPedido, VendaPedidoParcela, CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoParcela.Registro " + Chr(13)
    SQL = SQL + " AND   VendaPedido.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    SQL = SQL + " AND   VendaPedido.CanceladoOk IS NULL " + Chr(13)
    SQL = SQL + " AND   VendaPedido.ConferidoOk = " + MSqlStr("X") + " " + Chr(13)
    SQL = SQL + " AND   VendaPedido.ReceberOk IS NULL " + Chr(13)
    SQL = SQL + " AND   VendaPedido.ConferidoOk IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   VendaPedido.DataPedido <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedido.Condicao <> '01'" + Chr(13)
    SQL = SQL + " AND   (CadTipoMovimento.Receber = " + MSqlStr("X") + " " + Chr(13)
    SQL = SQL + "  OR " + Chr(13)
    SQL = SQL + "  CadTipoMovimento.Devolucao = " + MSqlStr("X") + " " + Chr(13)
    SQL = SQL + "  )" + Chr(13)
    SQL = SQL + " GROUP BY  VendaPedido.Empresa , VendaPedido.DataPedido "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Lista.Clear
    While Not (TblCons.EOF)
        Lista.AddItem (TblCons("Emp") + "-" + Format(TblCons("Dat"), "DD/MM/YYYY"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub Lista_Click()
    TxtEmpresa = Mid(Lista, 1, 2)
    TxtData = Mid(Lista, 4)
End Sub
Private Sub CmdImpOK_Click()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    If TxtEmpresa = "" Then Exit Sub
    If TxtData = "" Then Exit Sub
    Lista.RemoveItem (Lista.ListIndex)
    Screen.MousePointer = vbHourglass
    Titulo = Me.Caption
    SQL = "SELECT COUNT(*) FROM VendaPedido, CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE VendaPedido.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND   VendaPedido.CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedido.ConferidoOk = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND   VendaPedido.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " AND   VendaPedido.DataPedido = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + " AND   VendaPedido.ReceberOk IS NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedido.ConferidoOk IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   VendaPedido.DataPedido <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedido.Condicao <> '01'" + Chr(13)
    SQL = SQL + " AND   (CadTipoMovimento.Receber = " + MSqlStr("X") + Chr(13)
    SQL = SQL + "  OR" + Chr(13)
    SQL = SQL + "  CadTipoMovimento.Devolucao = " + MSqlStr("X") + Chr(13)
    SQL = SQL + "  )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        Screen.MousePointer = 0
        MsgBox "Não existe Pedidos a serem efetivadas", vbCritical, "Atenção!"
        Unload Me
        Exit Sub
    End If
    Tam = MNull(TblCons(0))
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = Tam
    Termometro.Visible = True
    '****************************************************************************************************************************
    SQL = "SELECT VendaPedido.Registro AS Registro " + Chr(13)
    SQL = SQL + " FROM VendaPedido, CadTipoMovimento" + Chr(13)
    SQL = SQL + " WHERE VendaPedido.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND   VendaPedido.CanceladoOk IS NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedido.ConferidoOk = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND   VendaPedido.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " AND   VendaPedido.DataPedido = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + " AND   VendaPedido.ReceberOk IS NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedido.ConferidoOk IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   VendaPedido.DataPedido <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   VendaPedido.Condicao <> '01'" + Chr(13)
    SQL = SQL + " AND   (CadTipoMovimento.Receber = " + MSqlStr("X") + Chr(13)
    SQL = SQL + "  OR" + Chr(13)
    SQL = SQL + "  CadTipoMovimento.Devolucao = " + MSqlStr("X") + Chr(13)
    SQL = SQL + "  )" + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblConsRegistro = AbreTabela.SqlSELECT(SQL)
    TblConsRegistro.MoveFirst
    While Not (TblConsRegistro.EOF)
        '************************************************************************************************************************
        SQL = "SELECT * FROM VendaPedido WHERE Registro = " + AspTip + TblConsRegistro("Registro") + AspTip
        Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        SQL = "SELECT * FROM VendaPedidoParcela WHERE Registro = " + AspTip + TblConsRegistro("Registro") + AspTip + " ORDER BY Ordem"
        Set TblConsVendaPedidoParcela = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        If Not (TblConsVendaPedidoParcela.EOF) Then
            TblConsVendaPedidoParcela.MoveFirst
            While Not (TblConsVendaPedidoParcela.EOF)
                If Termometro.Value + 1 > Termometro.Max Then Termometro.Max = Termometro.Value + 1
                Termometro.Value = Termometro.Value + 1
                '****************************************************************************************************************
                RecRegistro = PSqlRegSeq("CartDocumento")
                '****************************************************************************************************************
                RecEmpresa = TblConsVendaPedido("Empresa")
                '****************************************************************************************************************
                SQL = "SELECT DocumentoEspecieRec FROM CadTipoMovimento WHERE Codigo = " + AspTip + TblConsVendaPedido("TipoMovimento") + AspTip
                Set TblConsTipoDocumento = AbreTabela.SqlSELECT(SQL)
                RecEspecie = TblConsTipoDocumento("DocumentoEspecieRec")
                If IsNull(RecEspecie) Then
                    MsgBox "O TIPO DE MOVIMENTO " + TblConsVendaPedido("TipoMovimento") + " ESTA SEM ESPECIE" + Chr(13) + "PARA CARGA DE CONTAS A RECEBER ...", vbCritical, "Atenção !!! Mude Agora em outra seção"
                    Exit Sub
                End If
                Set TblConsTipoDocumento = Nothing
                '****************************************************************************************************************
                RecParcial = "00"
                CartDocumento = TblConsVendaPedido("Nota") + "-" + TblConsVendaPedidoParcela("Ordem")
                RecDevedor = TblConsVendaPedido("Destinatario")
                RecEmissao = Format(TblConsVendaPedido("DataPedido"), "DD/MM/YYYY")
                RecValor = MVal(TblConsVendaPedidoParcela("Valor"))
                If Not (IsNull(TblConsVendaPedido("Local"))) Then
                    RecLocal = TblConsVendaPedido("Local")
                Else
                    RecLocal = "00"
                End If
                RecTipoEntrada = TblConsVendaPedido("TipoMovimento")
                SQL = "SELECT * FROM CadLocCobranca WHERE Codigo = " + AspTip + RecLocal + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                RecTipoRecebimento = TblCons("TipoRecebimento")
                Set TblCons = Nothing
                RecBoleto = MNull(TblConsVendaPedidoParcela("Boleto"))
                RecLimiteDesconto = Format(TblConsVendaPedidoParcela("DescontoData"), "DD/MM/YYYY")
                RecDescontoConcedido = TblConsVendaPedidoParcela("DescontoValor")
                RecVencimento = Format(TblConsVendaPedidoParcela("Vencimento"), "DD/MM/YYYY")
                RecPagamento = ""
                RecAssociado = TblConsVendaPedido("Associado")
                RecValorPago = 0
                RecValorJuros = 0
                RecValorDescontos = 0
                RecObservacao = "": If Not IsNull(TblConsVendaPedido("Observacao")) Then RecObservacao = TblConsVendaPedido("Observacao")
                RecPedido = Right(TblConsVendaPedido("Registro"), 6)
                RecUsuario = UsuarioOracle
                RecBarra = ""
                RecBarraLote = ""
                RecRemessaBanco = ""
                RecRemessaAgencia = ""
                RecRemessaConta = ""
                RecRemessaData = ""
                RecRetornoData = ""
                RecNotasQuantidade = "1"
                RecNotasNumeracao = TblConsVendaPedido("Nota")
                RecFinanceiroOk = ""
                RecRemessaOk = ""
                '****************************************************************************************************************
                NCpo = 0
                NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = RecRegistro: CpoMas(NCpo) = "######"
                NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = RecEmpresa: CpoMas(NCpo) = "##"
                NCpo = NCpo + 1: Cpo(NCpo) = "Especie": CpoTxt(NCpo) = RecEspecie: CpoMas(NCpo) = "A2"
                NCpo = NCpo + 1: Cpo(NCpo) = "Parcial": CpoTxt(NCpo) = RecParcial: CpoMas(NCpo) = "##"
                NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = CartDocumento: CpoMas(NCpo) = "######-##"
                NCpo = NCpo + 1: Cpo(NCpo) = "Devedor": CpoTxt(NCpo) = RecDevedor: CpoMas(NCpo) = "#####-#"
                NCpo = NCpo + 1: Cpo(NCpo) = "Emissao": CpoTxt(NCpo) = RecEmissao: CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = RecValor: CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = RecTipoEntrada: CpoMas(NCpo) = "###"
                NCpo = NCpo + 1: Cpo(NCpo) = "TipoRecebimento": CpoTxt(NCpo) = RecTipoRecebimento: CpoMas(NCpo) = "###"
                NCpo = NCpo + 1: Cpo(NCpo) = "Boleto": CpoTxt(NCpo) = RecBoleto: CpoMas(NCpo) = "A30"
                NCpo = NCpo + 1: Cpo(NCpo) = "LimiteDesconto": CpoTxt(NCpo) = RecLimiteDesconto: CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "DescontoConcedido": CpoTxt(NCpo) = RecDescontoConcedido: CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "Vencimento": CpoTxt(NCpo) = RecVencimento: CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "Pagamento": CpoTxt(NCpo) = RecPagamento: CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = RecAssociado: CpoMas(NCpo) = "####"
                NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = RecLocal: CpoMas(NCpo) = "##"
                NCpo = NCpo + 1: Cpo(NCpo) = "ValorPago": CpoTxt(NCpo) = RecValorPago: CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "ValorJuros": CpoTxt(NCpo) = RecValorJuros: CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "ValorDescontos": CpoTxt(NCpo) = RecValorDescontos: CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = RecObservacao: CpoMas(NCpo) = "A50"
                NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = RecPedido: CpoMas(NCpo) = "######"
                NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = RecUsuario: CpoMas(NCpo) = "A10"
                NCpo = NCpo + 1: Cpo(NCpo) = "Barra": CpoTxt(NCpo) = RecBarra: CpoMas(NCpo) = "A50"
                NCpo = NCpo + 1: Cpo(NCpo) = "BarraLote": CpoTxt(NCpo) = RecBarraLote: CpoMas(NCpo) = "######"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaBanco": CpoTxt(NCpo) = RecRemessaBanco: CpoMas(NCpo) = "###"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaAgencia": CpoTxt(NCpo) = RecRemessaAgencia: CpoMas(NCpo) = "#######"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaConta": CpoTxt(NCpo) = RecRemessaConta: CpoMas(NCpo) = "######"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaData": CpoTxt(NCpo) = RecRemessaData: CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "RetornoData": CpoTxt(NCpo) = RecRetornoData: CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "NotasQuantidade": CpoTxt(NCpo) = RecNotasQuantidade: CpoMas(NCpo) = "99#"
                NCpo = NCpo + 1: Cpo(NCpo) = "NotasNumeracao": CpoTxt(NCpo) = RecNotasNumeracao: CpoMas(NCpo) = "A256"
                NCpo = NCpo + 1: Cpo(NCpo) = "FinanceiroOk": CpoTxt(NCpo) = RecFinanceiroOk: CpoMas(NCpo) = "A1"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaOK": CpoTxt(NCpo) = RecRemessaOk: CpoMas(NCpo) = "A1"
                '********************************* MULTIUSUARIO *****************************************************************
                Mult = False
10
                SQL = "SELECT * FROM CartDocumento WHERE Registro = " + AspTip + RecRegistro + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    Set TblCons = Nothing
                    Mult = True
                    '************************************************************************************************************
                    RecRegistro = PSqlRegSeq("CartDocumento")
                    CpoTxt(1) = RecRegistro
                    '************************************************************************************************************
                    GoTo 10
                End If
                Set TblCons = Nothing
                SQL = "INSERT INTO CartDocumento(" + Chr(13)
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
                '****************************************************************************************************************
                SQL = "DELETE CartDocumentoNota WHERE " + Chr(13)
                SQL = SQL + " Empresa = " + MSqlStr(RecEmpresa) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Especie  = " + MSqlStr(RecEspecie) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Documento  = " + MSqlStr(CartDocumento) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Nota  = " + MSqlStr(CartDocumento) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Devedor = " + MSqlStr(RecDevedor) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = "INSERT INTO CartDocumentoNota (" + Chr(13)
                SQL = SQL + " Empresa , " + Chr(13)
                SQL = SQL + " Especie , " + Chr(13)
                SQL = SQL + " Documento , " + Chr(13)
                SQL = SQL + " Nota ," + Chr(13)
                SQL = SQL + " Data , " + Chr(13)
                SQL = SQL + " Valor , " + Chr(13)
                SQL = SQL + " Devedor) " + Chr(13)
                SQL = SQL + " VALUES( " + Chr(13)
                SQL = SQL + AspTip + RecEmpresa + AspTip + ", " + Chr(13)
                SQL = SQL + AspTip + RecEspecie + AspTip + ", " + Chr(13)
                SQL = SQL + AspTip + CartDocumento + AspTip + ", "
                SQL = SQL + AspTip + CartDocumento + AspTip + ", "
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = RecEmissao: Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)
                MascMsg = "Nao": MascTip = "9999999#.##": MascCpo = RecValor: Mascara
                SQL = SQL + AspTip + MascRet + AspTip + ", " + Chr(13)
                SQL = SQL + AspTip + RecDevedor + AspTip + ") "
                On Error Resume Next
                AbreTabela.SqlSELECT (SQL)
                On Error GoTo 0
                '****************************************************************************************************************
                Me.Caption = "Pedidos de Vendas :" + TblConsVendaPedido("Registro") + " REG:" + RecRegistro
                '****************************************************************************************************************
                TblConsVendaPedidoParcela.MoveNext
            Wend
        End If
        Set TblConsVendaPedidoParcela = Nothing
        '************************************************************************************************************************
        SQL = "UPDATE VendaPedido SET " + Chr(13)
        SQL = SQL + " ReceberOk = " + MSqlStr("X")
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Registro = " + AspTip + TblConsRegistro("Registro") + AspTip
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Set TblConsVendaPedido = Nothing
        TblConsRegistro.MoveNext
    Wend
    Set TblConsRegistro = Nothing
    Close #1
    Termometro.Value = 0
    '****************************************************************************************************************************
    Termometro.Visible = False
    Screen.MousePointer = 0
    TxtEmpresa = ""
    TxtData = ""
    Lista.SetFocus
    Me.Caption = Titulo
    Exit Sub
End Sub
Private Sub TxtEmpresa_GotFocus()
    If TxtRegistro <> "" And TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa")
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
    End If
    DescricaoEmpresa
End Sub
Private Sub DescricaoEmpresa()
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        If TxtEmpresa <> "" Then
            MsgBox "Empresa não cadastrada", vbExclamation, "Atenção ..."
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtData_GotFocus()
    If (TxtData = "" Or Val(TxtData) = 0) Then
        TxtData = CStr(TblWorkEmp("Data"))
    End If
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
