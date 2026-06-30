VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmFinCartRx 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importação da Carteira de Cobrança"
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
   Icon            =   "FrmFinCartRx.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6405
      Left            =   30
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
      Begin VB.ListBox ListaData 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3660
         Left            =   5550
         TabIndex        =   6
         Top             =   1185
         Width           =   2300
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2910
         MaxLength       =   10
         TabIndex        =   8
         Top             =   1785
         Width           =   1140
      End
      Begin VB.TextBox TxtLote 
         Alignment       =   2  'Center
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   2910
         MaxLength       =   6
         TabIndex        =   4
         Top             =   1395
         Width           =   720
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   915
         Left            =   180
         Picture         =   "FrmFinCartRx.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5415
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   885
         Left            =   6140
         Picture         =   "FrmFinCartRx.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5430
         Width           =   5000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   705
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   11205
         _Version        =   65536
         _ExtentX        =   19764
         _ExtentY        =   1244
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
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Este módulo importa da Carteira de Cobrança os Documentos"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   495
            Left            =   90
            TabIndex        =   2
            Top             =   180
            Width           =   10905
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   150
         Top             =   5070
         Visible         =   0   'False
         Width           =   10935
         _ExtentX        =   19288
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
         Picture         =   "FrmFinCartRx.frx":0EDE
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Image Image2 
         Height          =   720
         Left            =   10380
         Picture         =   "FrmFinCartRx.frx":0EFA
         Stretch         =   -1  'True
         Top             =   4230
         Width           =   750
      End
      Begin VB.Image Image1 
         Height          =   3975
         Left            =   8880
         Picture         =   "FrmFinCartRx.frx":17C4
         Stretch         =   -1  'True
         Top             =   990
         Width           =   2250
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "&Data :     "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   850
         TabIndex        =   7
         Top             =   1785
         Width           =   735
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "DATAS NÃO EFETIVADAS"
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
         Left            =   5550
         TabIndex        =   5
         Top             =   990
         Width           =   2300
      End
      Begin VB.Label LblLote 
         AutoSize        =   -1  'True
         Caption         =   "&Lote :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   850
         TabIndex        =   3
         Top             =   1395
         Width           =   465
      End
   End
End
Attribute VB_Name = "FrmFinCartRx"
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
    Me.Show: DoEvents
    DoEvents
    TxtData = ""
    CarregaData
End Sub
Private Sub CarregaData()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaData.Clear
    '*****************************************************************************************************************************
    SQL = " SELECT Pagamento AS  Data FROM CartDocumento " + Chr(13)
    SQL = SQL + " WHERE FinanceiroBx IS NULL " + Chr(13)
    SQL = SQL + " AND   Pagamento IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   Pagamento >= " + MSqlDat(CDate(TblWorkEmp("Data")) - 90)
    SQL = SQL + " GROUP BY Pagamento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaData.AddItem ("  " + Format(TblCons("Data"), "DD/MM/YYYY"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub ListaData_Click()
    DataSelecao = Trim(ListaData)
    TxtData = Trim(ListaData)
End Sub
Private Sub CmdImpOK_Click()
     '****************************************************************************************************************************
     If TxtLote = "" Then TxtLote.SetFocus: Exit Sub
     '****************************************************************************************************************************
     If TxtData = "" Then TxtLote.SetFocus: Exit Sub
     '****************************************************************************************************************************
     Dim Mult As Boolean
     Dim Cpo(99) As String
     Dim CpoDad As String
     Dim CpoMas(99) As String
     Dim CpoTxt(99) As String
     Dim CpoOk As Boolean
     '****************************************************************************************************************************
     Screen.MousePointer = vbHourglass
     '****************************************************************************************************************************
     Arquivo.BeginTrans
     '****************************************************************************************************************************
     SQL = " SELECT MAX(FinMovimento.Registro) AS  Registro FROM FinMovimento"
     Set TblFinMovimento = AbreTabela.SqlSELECT(SQL)
     If IsNull(TblFinMovimento("Registro")) Then
         Registro = "0"
     Else
         Registro = CStr(Val(TblFinMovimento("Registro")))
     End If
     Set TblFinMovimento = Nothing
     
     '****************************************************************************************************************************
     '*********************************** ESPÉCIE CC - CARTÕES *******************************************************************
     '****************************************************************************************************************************
     SQL = " SELECT B.Empresa,C.Local,L.Nome,L.Banco,C.TipoRecebimento,C.TipoEntrada,C.Especie,C.Devedor,D.Nome AS DevedorNome," + Chr(13)
     SQL = SQL + " SUM(C.Valor) AS ValorDocs," + Chr(13)
     SQL = SQL + " SUM(C.ValorPago) AS ValorPago," + Chr(13)
     SQL = SQL + " SUM(C.ValorJuros) AS ValorJuros," + Chr(13)
     SQL = SQL + " SUM(C.ValorDescontos) AS ValorDescontos" + Chr(13)
     SQL = SQL + " FROM  CartDocumento C,CadLocCobranca L,CadBanco B,CadDestinatario D" + Chr(13)
     SQL = SQL + " WHERE C.Local = L.Codigo " + Chr(13)
     SQL = SQL + " AND   L.Banco = B.Codigo " + Chr(13)
     SQL = SQL + " AND   C.Devedor = D.Codigo " + Chr(13)
     SQL = SQL + " AND   C.FinanceiroBx IS NULL " + Chr(13)
     SQL = SQL + " AND   C.Pagamento = " + MSqlDat(TxtData) + Chr(13)
     SQL = SQL + " AND   C.Especie = " + MSqlStr("CC") + Chr(13)
     SQL = SQL + " GROUP BY B.Empresa,C.Local,L.Nome,L.Banco,C.TipoRecebimento,C.TipoEntrada,C.Especie,C.Devedor,D.Nome"
     '****************************************************************************************************************************
     Termometro.Visible = True
     Termometro.Min = 0
     Termometro.Max = PSqlCount(SQL) + 1
     Termometro.Value = 0
     '****************************************************************************************************************************
     Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
     '****************************************************************************************************************************
     If Not (TblCartDocumento.EOF) Then
         TblCartDocumento.MoveFirst
         While Not (TblCartDocumento.EOF)
             '********************************************************************************************************************
             Termometro.Value = Termometro.Value + 1: DoEvents
             '********************************************************************************************************************
             Me.Caption = "Efetivando Recebimento  -  Banco : " + TblCartDocumento("Banco")
             '********************************************************************************************************************
             Registro = Registro + 1
             '********************************************************************************************************************
             ValorDocs = TblCartDocumento("ValorDocs")
             ValorPago = TblCartDocumento("ValorPago")
             ValorJuros = TblCartDocumento("ValorJuros")
             ValorDescontos = TblCartDocumento("ValorDescontos")
             '********************************************************************************************************************
             NCpo = 0
             NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
             '********************************************************************************************************************
             NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Vinculo_EmpresaCabeca(TblCartDocumento("Empresa"), "Financeiro"): CpoMas(NCpo) = "##"
             NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = TblCartDocumento("Banco"): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
             NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TblCartDocumento("TipoRecebimento"): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TblCartDocumento("TipoEntrada"): CpoMas(NCpo) = "###"
             '********************************************************************************************************************
             SQL = " SELECT  Nome , Debite , NVL(CF,'0000000') AS CF " + Chr(13)
             SQL = SQL + " FROM CadTipoMovimento " + Chr(13)
             SQL = SQL + " WHERE Codigo = " + AspTip + TblCartDocumento("TipoRecebimento") + AspTip + " " + Chr(13)
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             Debite = TblCons("Debite")
             CF = TblCons("CF")
             Historico = Trim(TblCons("Nome")) + " LOCAL : " + TblCartDocumento("Local") + "-" + TblCartDocumento("Nome") + " DEVEDOR : " + TblCartDocumento("Devedor") + " " + TblCartDocumento("DevedorNome")
             Set TblCons = Nothing
             '********************************************************************************************************************
             Historico = Historico + " VR.DOCS. R$" + Trim(MFormat(ValorDocs, "99999.99#,##"))
             If ValorJuros > 0 Then
                Historico = Historico + " VR.JUROS R$" + Trim(MFormat(ValorJuros, "99999.99#,##"))
             End If
             If ValorDescontos > 0 Then
                Historico = Historico + " VR.DESC. R$" + Trim(MFormat(ValorDescontos, "99999.99#,##"))
             End If
             '********************************************************************************************************************
             NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = Historico: CpoMas(NCpo) = "A200"
             NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Format(TxtData, "DDMMYY") + "-" + TblCartDocumento("Especie"): CpoMas(NCpo) = "A10"
             NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = ValorPago: CpoMas(NCpo) = "999999999999#.##"
             NCpo = NCpo + 1: Cpo(NCpo) = "ValorFinanceiro": CpoTxt(NCpo) = ValorPago: CpoMas(NCpo) = "999999999999#.##"
             NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "D": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "CCusto": CpoTxt(NCpo) = "00000": CpoMas(NCpo) = "#####"
             NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = CF: CpoMas(NCpo) = "#######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = Debite: CpoMas(NCpo) = "###########-#"
             '********************************************************************************************************************
             SQL = " SELECT  Contabil " + Chr(13)
             SQL = SQL + " FROM CadBanco " + Chr(13)
             SQL = SQL + " WHERE Codigo = " + AspTip + TblCartDocumento("Banco") + AspTip
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             Credite = TblCons("Contabil")
             Set TblCons = Nothing
             NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = Credite: CpoMas(NCpo) = "###########-#"
             NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
             NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivar": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivado": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = UsuarioOracle: CpoMas(NCpo) = "A30"
             NCpo = NCpo + 1: Cpo(NCpo) = "BancoTransf": CpoTxt(NCpo) = "": CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "RegistroPartida": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "CARTEIRA": CpoMas(NCpo) = "A10"
             '********************************************************************************************************************
             RegImp = RegImp + 1
             '********************************************************************************************************************
             SQL = "INSERT INTO FinMovimento(" + Chr(13)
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
             '********************************************************************************************************************
             SQL = "UPDATE  CartDocumento Set " + Chr(13)
             SQL = SQL + " FinanceiroBx  = " + MSqlStr("X") + "," + Chr(13)
             SQL = SQL + " Financeiro  = " + MSqlStr(MFormat(Registro, "######")) + Chr(13)
             SQL = SQL + " WHERE Local = " + MSqlStr(TblCartDocumento("Local")) + Chr(13)
             SQL = SQL + " AND   TipoRecebimento = " + MSqlStr(TblCartDocumento("TipoRecebimento")) + Chr(13)
             SQL = SQL + " AND   TipoEntrada = " + MSqlStr(TblCartDocumento("TipoEntrada")) + Chr(13)
             SQL = SQL + " AND   Especie = " + MSqlStr(TblCartDocumento("Especie")) + Chr(13)
             SQL = SQL + " AND   FinanceiroBx IS NULL " + Chr(13)
             SQL = SQL + " AND   Pagamento = " + MSqlDat(TxtData) + Chr(13)
             SQL = SQL + " AND   Especie = " + MSqlStr("CC")
             AbreTabela.SqlSELECT (SQL)
             TblCartDocumento.MoveNext
        Wend
    End If
    Set TblCartDocumento = Nothing
    '********************************************************************************************************************

     
     
     
     '****************************************************************************************************************************
     '*********************************** DEMAIS ESPÉCIES DIF. DE CC - CARTÕES ***************************************************
     '****************************************************************************************************************************
     SQL = " SELECT B.Empresa,C.Local,L.Nome,L.Banco,C.TipoRecebimento,C.TipoEntrada,C.Especie," + Chr(13)
     SQL = SQL + " SUM(C.Valor) AS ValorDocs," + Chr(13)
     SQL = SQL + " SUM(C.ValorPago) AS ValorPago," + Chr(13)
     SQL = SQL + " SUM(C.ValorJuros) AS ValorJuros," + Chr(13)
     SQL = SQL + " SUM(C.ValorDescontos) AS ValorDescontos" + Chr(13)
     SQL = SQL + " FROM  CartDocumento C,CadLocCobranca L,CadBanco B" + Chr(13)
     SQL = SQL + " WHERE C.Local = L.Codigo " + Chr(13)
     SQL = SQL + " AND   L.Banco = B.Codigo " + Chr(13)
     SQL = SQL + " AND   C.FinanceiroBx IS NULL " + Chr(13)
     SQL = SQL + " AND   C.Pagamento = " + MSqlDat(TxtData) + Chr(13)
     SQL = SQL + " AND   C.Especie <> " + MSqlStr("CC") + Chr(13)
     SQL = SQL + " GROUP BY B.Empresa,C.Local,L.Nome,L.Banco,C.TipoRecebimento,C.TipoEntrada,C.Especie"
     '****************************************************************************************************************************
     Termometro.Visible = True
     Termometro.Min = 0
     Termometro.Max = PSqlCount(SQL) + 1
     Termometro.Value = 0
     '****************************************************************************************************************************
     Set TblCartDocumento = AbreTabela.SqlSELECT(SQL)
     '****************************************************************************************************************************
     If Not (TblCartDocumento.EOF) Then
         TblCartDocumento.MoveFirst
         While Not (TblCartDocumento.EOF)
             '********************************************************************************************************************
             Termometro.Value = Termometro.Value + 1: DoEvents
             '********************************************************************************************************************
             Me.Caption = "Efetivando Recebimento  -  Banco : " + TblCartDocumento("Banco")
             '********************************************************************************************************************
             Registro = Registro + 1
             '********************************************************************************************************************
             ValorDocs = TblCartDocumento("ValorDocs")
             ValorPago = TblCartDocumento("ValorPago")
             ValorJuros = TblCartDocumento("ValorJuros")
             ValorDescontos = TblCartDocumento("ValorDescontos")
             '********************************************************************************************************************
             NCpo = 0
             NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
             '********************************************************************************************************************
             NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Vinculo_EmpresaCabeca(TblCartDocumento("Empresa"), "Financeiro"): CpoMas(NCpo) = "##"
             NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Banco": CpoTxt(NCpo) = TblCartDocumento("Banco"): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
             NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TblCartDocumento("TipoRecebimento"): CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TblCartDocumento("TipoEntrada"): CpoMas(NCpo) = "###"
             '********************************************************************************************************************
             SQL = " SELECT  Nome , Debite , NVL(CF,'0000000') AS CF " + Chr(13)
             SQL = SQL + " FROM CadTipoMovimento " + Chr(13)
             SQL = SQL + " WHERE Codigo = " + AspTip + TblCartDocumento("TipoRecebimento") + AspTip + " " + Chr(13)
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             Debite = TblCons("Debite")
             CF = TblCons("CF")
             Historico = Trim(TblCons("Nome")) + " LOCAL DE COBRANÇA : " + TblCartDocumento("Local") + "-" + TblCartDocumento("Nome")
             Set TblCons = Nothing
             '********************************************************************************************************************
             Historico = Historico + " VR.DOCS. R$" + Trim(MFormat(ValorDocs, "99999.99#,##"))
             If ValorJuros > 0 Then
                Historico = Historico + " VR.JUROS R$" + Trim(MFormat(ValorJuros, "99999.99#,##"))
             End If
             If ValorDescontos > 0 Then
                Historico = Historico + " VR.DESC. R$" + Trim(MFormat(ValorDescontos, "99999.99#,##"))
             End If
             '********************************************************************************************************************
             NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = Historico: CpoMas(NCpo) = "A200"
             NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Format(TxtData, "DDMMYY") + "-" + TblCartDocumento("Especie"): CpoMas(NCpo) = "A10"
             NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = ValorPago: CpoMas(NCpo) = "999999999999#.##"
             NCpo = NCpo + 1: Cpo(NCpo) = "ValorFinanceiro": CpoTxt(NCpo) = ValorPago: CpoMas(NCpo) = "999999999999#.##"
             NCpo = NCpo + 1: Cpo(NCpo) = "DC": CpoTxt(NCpo) = "D": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "CCusto": CpoTxt(NCpo) = "00000": CpoMas(NCpo) = "#####"
             NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = CF: CpoMas(NCpo) = "#######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = Debite: CpoMas(NCpo) = "###########-#"
             '********************************************************************************************************************
             SQL = " SELECT  Contabil " + Chr(13)
             SQL = SQL + " FROM CadBanco " + Chr(13)
             SQL = SQL + " WHERE Codigo = " + AspTip + TblCartDocumento("Banco") + AspTip
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             Credite = TblCons("Contabil")
             Set TblCons = Nothing
             NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = Credite: CpoMas(NCpo) = "###########-#"
             NCpo = NCpo + 1: Cpo(NCpo) = "Efetivar": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
             NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivar": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "OkEfetivado": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
             NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = UsuarioOracle: CpoMas(NCpo) = "A30"
             NCpo = NCpo + 1: Cpo(NCpo) = "BancoTransf": CpoTxt(NCpo) = "": CpoMas(NCpo) = "###"
             NCpo = NCpo + 1: Cpo(NCpo) = "RegistroPartida": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
             NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = "CARTEIRA": CpoMas(NCpo) = "A10"
             '********************************************************************************************************************
             RegImp = RegImp + 1
             '********************************************************************************************************************
             SQL = "INSERT INTO FinMovimento(" + Chr(13)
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
             '********************************************************************************************************************
             SQL = "UPDATE  CartDocumento Set " + Chr(13)
             SQL = SQL + " FinanceiroBx  = " + MSqlStr("X") + "," + Chr(13)
             SQL = SQL + " Financeiro  = " + MSqlStr(MFormat(Registro, "######")) + Chr(13)
             SQL = SQL + " WHERE Local = " + MSqlStr(TblCartDocumento("Local")) + Chr(13)
             SQL = SQL + " AND   TipoRecebimento = " + MSqlStr(TblCartDocumento("TipoRecebimento")) + Chr(13)
             SQL = SQL + " AND   TipoEntrada = " + MSqlStr(TblCartDocumento("TipoEntrada")) + Chr(13)
             SQL = SQL + " AND   Especie = " + MSqlStr(TblCartDocumento("Especie")) + Chr(13)
             SQL = SQL + " AND   FinanceiroBx IS NULL " + Chr(13)
             SQL = SQL + " AND   Pagamento = " + MSqlDat(TxtData) + Chr(13)
             SQL = SQL + " AND   Especie <> " + MSqlStr("CC")
             AbreTabela.SqlSELECT (SQL)
             TblCartDocumento.MoveNext
        Wend
    End If
    Set TblCartDocumento = Nothing
    '********************************************************************************************************************
    Termometro.Value = Termometro.Max
    '********************************************************************************************************************
    Arquivo.CommitTrans
    Screen.MousePointer = 0
    '********************************************************************************************************************
    Me.Hide
    '********************************************************************************************************************
    If RegImp <> 0 Then
        MsgBox "Foram importados " + CStr(RegImp) + " Registro(s) ...", vbExclamation, "Atenção !!!"
    Else
        MsgBox "Não foi importado nenhum registro ...", vbExclamation, "Atenção !!!"
    End If
    '********************************************************************************************************************
    Unload Me
    Exit Sub
End Sub
Private Sub TxtLote_GotFocus()
    TxtLote = "200920"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLote_LostFocus()
    TxtLote.BackColor = &H80000005
    If Len(TxtLote) <> 0 Then
        MascTip = "######": MascCpo = TxtLote: Mascara: TxtLote = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

