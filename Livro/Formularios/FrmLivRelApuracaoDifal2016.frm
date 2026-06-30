VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelApuracaoDifal2016 
   Caption         =   "Livros de Apuração de Icms-Difal"
   ClientHeight    =   6435
   ClientLeft      =   60
   ClientTop       =   390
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
   Icon            =   "FrmLivRelApuracaoDifal2016.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6435
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6465
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   11475
      Begin VB.TextBox TxtCodigoReceita 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2800
         MaxLength       =   16
         TabIndex        =   4
         Top             =   620
         Width           =   1140
      End
      Begin VB.TextBox TxtDebEspecial 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   26
         Top             =   4460
         Width           =   1500
      End
      Begin VB.TextBox TxtSldCredTransportar 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         Locked          =   -1  'True
         TabIndex        =   32
         Top             =   4140
         Width           =   1500
      End
      Begin VB.TextBox TxtRecolhimento 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   24
         Top             =   3820
         Width           =   1500
      End
      Begin VB.TextBox TxtDeducoes 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   22
         Top             =   3500
         Width           =   1500
      End
      Begin VB.TextBox TxtSldDevAnt 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   20
         Top             =   3180
         Width           =   1500
      End
      Begin VB.TextBox TxtTotCredFcp 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   18
         Top             =   2860
         Width           =   1500
      End
      Begin VB.TextBox TxtOutCred 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   16
         Top             =   2540
         Width           =   1500
      End
      Begin VB.TextBox TxtTotCreditos 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   14
         Top             =   2220
         Width           =   1500
      End
      Begin VB.TextBox TxtTotDebFcp 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   12
         Top             =   1900
         Width           =   1500
      End
      Begin VB.TextBox TxtOutDeb 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   10
         Top             =   1580
         Width           =   1500
      End
      Begin VB.TextBox TxtTotDebitos 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   8
         Top             =   1260
         Width           =   1500
      End
      Begin VB.TextBox TxtSldCredAnt 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2800
         TabIndex        =   6
         Top             =   940
         Width           =   1500
      End
      Begin VB.ComboBox TxtUf 
         Height          =   330
         Left            =   2805
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   300
         Width           =   735
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   795
         Left            =   8400
         TabIndex        =   29
         ToolTipText     =   "Sair"
         Top             =   5460
         Width           =   2625
         _Version        =   65536
         _ExtentX        =   4621
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracaoDifal2016.frx":030A
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   795
         Left            =   5790
         TabIndex        =   28
         ToolTipText     =   "Gerar Relatório"
         Top             =   5460
         Width           =   2625
         _Version        =   65536
         _ExtentX        =   4621
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracaoDifal2016.frx":0624
      End
      Begin Threed.SSCommand CmdGravarOk 
         Height          =   795
         Left            =   3180
         TabIndex        =   30
         ToolTipText     =   "Gravar Valores"
         Top             =   5460
         Width           =   2625
         _Version        =   65536
         _ExtentX        =   4621
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracaoDifal2016.frx":093E
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   795
         Left            =   570
         TabIndex        =   27
         ToolTipText     =   "Filtrar Dados - Buscando Valores e Calcular"
         Top             =   5460
         Width           =   2625
         _Version        =   65536
         _ExtentX        =   4621
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracaoDifal2016.frx":1218
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   30
         Top             =   5970
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Até 31/12/2016"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   8200
         TabIndex        =   36
         Top             =   3600
         Width           =   2010
      End
      Begin VB.Label LblReceita 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "&Cod. Receita :"
         Height          =   210
         Left            =   400
         TabIndex        =   3
         Top             =   620
         Width           =   1020
      End
      Begin VB.Label LblMesAno 
         Alignment       =   2  'Center
         BackColor       =   &H00D6C6B5&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "MÊS : 01/00"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   5280
         TabIndex        =   35
         Top             =   840
         Width           =   5325
      End
      Begin VB.Label LblSldDevedorTransportar 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   2800
         TabIndex        =   34
         Top             =   4780
         Width           =   1500
      End
      Begin VB.Label TxtSldDevTransportar 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Devedor Transportar :"
         Height          =   210
         Left            =   400
         TabIndex        =   33
         Top             =   4780
         Width           =   2055
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2835
         Left            =   5280
         Picture         =   "FrmLivRelApuracaoDifal2016.frx":1AF2
         Stretch         =   -1  'True
         Top             =   1230
         Width           =   5325
      End
      Begin VB.Label LblDebEspecial 
         AutoSize        =   -1  'True
         Caption         =   "&Débito Especial :"
         Height          =   210
         Left            =   400
         TabIndex        =   25
         Top             =   4460
         Width           =   1185
      End
      Begin VB.Label LblSldCredTransportar 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Credor Transportar :"
         Height          =   210
         Left            =   400
         TabIndex        =   31
         Top             =   4140
         Width           =   1935
      End
      Begin VB.Label LblRecolhimento 
         AutoSize        =   -1  'True
         Caption         =   "&Recolhimento :"
         Height          =   210
         Left            =   400
         TabIndex        =   23
         Top             =   3820
         Width           =   1050
      End
      Begin VB.Label LblDeducoes 
         AutoSize        =   -1  'True
         Caption         =   "&Deduções :"
         Height          =   210
         Left            =   400
         TabIndex        =   21
         Top             =   3500
         Width           =   825
      End
      Begin VB.Label LblSldDevAnt 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Devedor Anterior :"
         Height          =   210
         Left            =   400
         TabIndex        =   19
         Top             =   3180
         Width           =   1785
      End
      Begin VB.Label LblTotCredFcp 
         AutoSize        =   -1  'True
         Caption         =   "&Total Créditos FCP :"
         Height          =   210
         Left            =   400
         TabIndex        =   17
         Top             =   2860
         Width           =   1410
      End
      Begin VB.Label LblOutCred 
         AutoSize        =   -1  'True
         Caption         =   "&Outros Créditos :"
         Height          =   210
         Left            =   400
         TabIndex        =   15
         Top             =   2540
         Width           =   1230
      End
      Begin VB.Label LblTotCreditos 
         AutoSize        =   -1  'True
         Caption         =   "&Total de Créditos :"
         Height          =   210
         Left            =   400
         TabIndex        =   13
         Top             =   2220
         Width           =   1305
      End
      Begin VB.Label LblTotDebFcp 
         AutoSize        =   -1  'True
         Caption         =   "&Total Débitos FCP :"
         Height          =   210
         Left            =   400
         TabIndex        =   11
         Top             =   1900
         Width           =   1350
      End
      Begin VB.Label LblOutDeb 
         AutoSize        =   -1  'True
         Caption         =   "&Outros Débitos :"
         Height          =   210
         Left            =   400
         TabIndex        =   9
         Top             =   1580
         Width           =   1170
      End
      Begin VB.Label LblTotDebitos 
         AutoSize        =   -1  'True
         Caption         =   "&Total de Débitos :"
         Height          =   210
         Left            =   405
         TabIndex        =   7
         Top             =   1260
         Width           =   1245
      End
      Begin VB.Label LblSldCredAnt 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Credor Anterior :"
         Height          =   210
         Left            =   400
         TabIndex        =   5
         Top             =   940
         Width           =   1665
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&UF :"
         Height          =   210
         Left            =   400
         TabIndex        =   1
         Top             =   300
         Width           =   285
      End
   End
End
Attribute VB_Name = "FrmLivRelApuracaoDifal2016"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim TabelaDestinatario As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    LblMesAno = "Mês/Ano : " + Format(TblWorkEmp("Data"), "MM/YYYY")
    Me.Show: DoEvents
    '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario"
    End If
    '****************************************************************************************************************************
    LimpaCampos
    CarregarUf
    TxtUf.SetFocus
End Sub
Private Sub CarregarUf()
    TxtUf.Clear
    TxtUf.AddItem ("AC")
    TxtUf.AddItem ("AL")
    TxtUf.AddItem ("AM")
    TxtUf.AddItem ("AP")
    TxtUf.AddItem ("BA")
    TxtUf.AddItem ("CE")
    TxtUf.AddItem ("DF")
    TxtUf.AddItem ("ES")
    TxtUf.AddItem ("FN")
    TxtUf.AddItem ("GO")
    TxtUf.AddItem ("MA")
    TxtUf.AddItem ("MG")
    TxtUf.AddItem ("MS")
    TxtUf.AddItem ("MT")
    TxtUf.AddItem ("PA")
    TxtUf.AddItem ("PB")
    TxtUf.AddItem ("PE")
    TxtUf.AddItem ("PI")
    TxtUf.AddItem ("PR")
    TxtUf.AddItem ("RJ")
    TxtUf.AddItem ("RN")
    TxtUf.AddItem ("RO")
    TxtUf.AddItem ("RR")
    TxtUf.AddItem ("RS")
    TxtUf.AddItem ("SC")
    TxtUf.AddItem ("SE")
    TxtUf.AddItem ("SP")
    TxtUf.AddItem ("TO")
End Sub
Private Sub CmdFiltrar_Click()
    Me.Hide
    Msg = MsgBox("Deseja Importar Movimentos de Débito e Crédito ???", vbQuestion + vbYesNo, "Atenção !!!")
    Me.Show: DoEvents
    If Msg = vbNo Then Exit Sub
    '****************************************************************************************************************************
    CmdFiltrar.Enabled = False
    CmdGravarOk.Enabled = False
    CmdImpOk.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT C.UF," + Chr(13)
    SQL = SQL + " SUM(I.IcmsDest) AS VrCredito,SUM(I.Fecp) AS VrFecp" + Chr(13)
    SQL = SQL + " FROM EstGems G,EstGemsItem I,CadFornecedor F,Cep C" + Chr(13)
    SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
    SQL = SQL + " AND   G.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  LivrosIcms='X')" + Chr(13)
    SQL = SQL + " GROUP BY C.UF"
    Set TblConsCredito = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCredito.EOF) Then
        TblConsCredito.MoveFirst
        While Not (TblConsCredito.EOF)
            '********************************************************************************************************************
            SQL = " SELECT CodigoReceita" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT CodigoReceita FROM LivSaldoApuDifal" + Chr(13)
            SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "       AND   UF      = " + MSqlStr(TblConsCredito("Uf")) + Chr(13)
            SQL = SQL + "       ORDER BY SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) DESC" + Chr(13)
            SQL = SQL + "      ) A" + Chr(13)
            SQL = SQL + " WHERE ROWNUM = 1"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CodigoReceita = MNull(TblCons("CodigoReceita"))
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   UF      = " + MSqlStr(TblConsCredito("Uf"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                SQL = " UPDATE LivSaldoApuDifal SET" + Chr(13)
                SQL = SQL + " CodigoReceita = " + MSqlStr(CodigoReceita) + "," + Chr(13)
                SQL = SQL + " TotCreditos = " + MSqlNum(TblConsCredito("VrCredito")) + "," + Chr(13)
                SQL = SQL + " TotCredFcp = " + MSqlNum(TblConsCredito("VrFecp")) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   UF      = " + MSqlStr(TblConsCredito("Uf"))
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = " INSERT INTO  LivSaldoApuDifal (" + Chr(13)
                SQL = SQL + " Empresa            , " + Chr(13)
                SQL = SQL + " MesAno             , " + Chr(13)
                SQL = SQL + " UF                 , " + Chr(13)
                SQL = SQL + " CodigoReceita      , " + Chr(13)
                SQL = SQL + " SldCredAnt         , " + Chr(13)
                SQL = SQL + " TotDebitos         , " + Chr(13)
                SQL = SQL + " OutDeb             , " + Chr(13)
                SQL = SQL + " TotDebFcp          , " + Chr(13)
                SQL = SQL + " TotCreditos        , " + Chr(13)
                SQL = SQL + " OutCred            , " + Chr(13)
                SQL = SQL + " TotCredFcp         , " + Chr(13)
                SQL = SQL + " SldDevAnt          , " + Chr(13)
                SQL = SQL + " Deducoes           , " + Chr(13)
                SQL = SQL + " Recolhimento       , " + Chr(13)
                SQL = SQL + " SldCredTransportar , " + Chr(13)
                SQL = SQL + " DebEspecial        ) " + Chr(13)
                SQL = SQL + " VALUES             ( " + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)               'Empresa
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)  'MesAno
                SQL = SQL + MSqlStr(TblConsCredito("Uf")) + ", " + Chr(13)                'UF
                SQL = SQL + MSqlStr(CodigoReceita) + ", " + Chr(13)                       'CodigoReceita
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'SldCredAnt
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotDebitos
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'OutDeb
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotDebFcp
                SQL = SQL + MSqlNum(TblConsCredito("VrCredito")) + ", " + Chr(13)         'TotCreditos
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'OutCred
                SQL = SQL + MSqlNum(TblConsCredito("VrFecp")) + ", " + Chr(13)            'TotCredFcp
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'SldDevAnt
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'Deducoes
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'Recolhimento
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'SldCredTransportar
                SQL = SQL + MSqlNum(0) + ") " + Chr(13)                                   'DebEspecial
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblCons = Nothing
            TblConsCredito.MoveNext
        Wend
    End If
    Set TblConsCredito = Nothing
    '****************************************************************************************************************************
    '                            DEBITOS UF DE DESTINO
    '****************************************************************************************************************************
    SQL = " SELECT C.UF," + Chr(13)
    SQL = SQL + " SUM(I.IcmsDest) AS VrDebito,0 AS VrFecp" + Chr(13)
    SQL = SQL + " FROM VendaPedido P,VendaPedidoItem I," + TabelaDestinatario + " D,Cep C" + Chr(13)
    SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   P.Destinatario = D.Codigo" + Chr(13)
    SQL = SQL + " AND   D.Cep = C.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   P.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   P.EntSai = " + MSqlStr("S") + Chr(13)
    SQL = SQL + " AND   P.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  LivrosIcms='X')" + Chr(13)
    SQL = SQL + " GROUP BY C.UF"
    Set TblConsDebito = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDebito.EOF) Then
        TblConsDebito.MoveFirst
        While Not (TblConsDebito.EOF)
            SQL = " SELECT SUM(DECODE(P.GnrePagamento,NULL,0," + MSqlNum(TblConsDebito("VrDebito")) + ")) AS VrRecolhimento" + Chr(13)
            SQL = SQL + " FROM VendaPedido P," + TabelaDestinatario + " D,Cep C" + Chr(13)
            SQL = SQL + " WHERE P.Destinatario = D.Codigo" + Chr(13)
            SQL = SQL + " AND   D.Cep = C.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   P.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND   C.UF     = " + MSqlStr(TblConsDebito("Uf"))
            SQL = SQL + " AND   P.EntSai = " + MSqlStr("S") + Chr(13)
            SQL = SQL + " AND   P.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  LivrosIcms='X')" + Chr(13)
            Set TblConsRecolhimento = AbreTabela.SqlSELECT(SQL)
            VrRecolhimento = TblConsRecolhimento("VrRecolhimento")
            Set TblConsRecolhimento = Nothing
            '********************************************************************************************************************
            SQL = " SELECT CodigoReceita" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT CodigoReceita FROM LivSaldoApuDifal" + Chr(13)
            SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "       AND   UF      = " + MSqlStr(TblConsDebito("Uf")) + Chr(13)
            SQL = SQL + "       ORDER BY SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) DESC" + Chr(13)
            SQL = SQL + "      ) A" + Chr(13)
            SQL = SQL + " WHERE ROWNUM = 1"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CodigoReceita = MNull(TblCons("CodigoReceita"))
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   UF      = " + MSqlStr(TblConsDebito("Uf"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                SQL = " UPDATE LivSaldoApuDifal SET" + Chr(13)
                SQL = SQL + " CodigoReceita = " + MSqlStr(CodigoReceita) + "," + Chr(13)
                SQL = SQL + " TotDebitos = " + MSqlNum(TblConsDebito("VrDebito")) + "," + Chr(13)
                SQL = SQL + " TotDebFcp = " + MSqlNum(TblConsDebito("VrFecp")) + "," + Chr(13)
                SQL = SQL + " Recolhimento = " + MSqlNum(VrRecolhimento) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   UF      = " + MSqlStr(TblConsDebito("Uf"))
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = " INSERT INTO  LivSaldoApuDifal (" + Chr(13)
                SQL = SQL + " Empresa            , " + Chr(13)
                SQL = SQL + " MesAno             , " + Chr(13)
                SQL = SQL + " UF                 , " + Chr(13)
                SQL = SQL + " CodigoReceita      , " + Chr(13)
                SQL = SQL + " SldCredAnt         , " + Chr(13)
                SQL = SQL + " TotDebitos         , " + Chr(13)
                SQL = SQL + " OutDeb             , " + Chr(13)
                SQL = SQL + " TotDebFcp          , " + Chr(13)
                SQL = SQL + " TotCreditos        , " + Chr(13)
                SQL = SQL + " OutCred            , " + Chr(13)
                SQL = SQL + " TotCredFcp         , " + Chr(13)
                SQL = SQL + " SldDevAnt          , " + Chr(13)
                SQL = SQL + " Deducoes           , " + Chr(13)
                SQL = SQL + " Recolhimento       , " + Chr(13)
                SQL = SQL + " SldCredTransportar , " + Chr(13)
                SQL = SQL + " DebEspecial        , " + Chr(13)
                SQL = SQL + " SldDevTransportar ) " + Chr(13)
                SQL = SQL + " VALUES             ( " + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)               'Empresa
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)  'MesAno
                SQL = SQL + MSqlStr(TblConsDebito("Uf")) + ", " + Chr(13)                 'UF
                SQL = SQL + MSqlStr(CodigoReceita) + ", " + Chr(13)                       'CodigoReceita
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'SldCredAnt
                SQL = SQL + MSqlNum(TblConsDebito("VrDebito")) + ", " + Chr(13)           'TotDebitos
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'OutDeb
                SQL = SQL + MSqlNum(TblConsDebito("VrFecp")) + ", " + Chr(13)             'TotDebFcp
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotCreditos
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'OutCred
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotCredFcp
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'SldDevAnt
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'Deducoes
                SQL = SQL + MSqlNum(VrRecolhimento) + ", " + Chr(13)                      'Recolhimento
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'SldCredTransportar
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'DebEspecial
                SQL = SQL + MSqlNum(0) + ") " + Chr(13)                                   'SldDevTransportar
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblCons = Nothing
            TblConsDebito.MoveNext
        Wend
    End If
    Set TblConsDebito = Nothing
    '****************************************************************************************************************************
    '                            DEBITOS UF DE ORIGEM
    '****************************************************************************************************************************
    SQL = " SELECT " + MSqlStr(EmpresaUF) + " AS UF," + Chr(13)
    SQL = SQL + " SUM(I.IcmsRemet) AS VrDebito,SUM(I.Fecp) AS VrFecp" + Chr(13)
    SQL = SQL + " FROM VendaPedido P,VendaPedidoItem I" + Chr(13)
    SQL = SQL + " WHERE P.Registro = I.Registro" + Chr(13)
    SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   P.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   P.EntSai = " + MSqlStr("S") + Chr(13)
    SQL = SQL + " AND   P.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  LivrosIcms='X')" + Chr(13)
   'SQL = SQL + " GROUP BY " + MSqlStr(EmpresaUF)
    Set TblConsDebito = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDebito.EOF) Then
        TblConsDebito.MoveFirst
        While Not (TblConsDebito.EOF)
            SQL = " SELECT SUM(DECODE(P.GnrePagamento,NULL,0," + MSqlNum(TblConsDebito("VrDebito") + TblConsDebito("VrFecp")) + ")) AS VrRecolhimento" + Chr(13)
            SQL = SQL + " FROM VendaPedido P" + Chr(13)
            SQL = SQL + " WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   P.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND   P.EntSai = " + MSqlStr("S") + Chr(13)
            SQL = SQL + " AND   P.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  LivrosIcms='X')" + Chr(13)
            Set TblConsRecolhimento = AbreTabela.SqlSELECT(SQL)
            VrRecolhimento = TblConsRecolhimento("VrRecolhimento")
            Set TblConsRecolhimento = Nothing
            '********************************************************************************************************************
            SQL = " SELECT CodigoReceita" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT CodigoReceita FROM LivSaldoApuDifal" + Chr(13)
            SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "       AND   UF      = " + MSqlStr(TblConsDebito("Uf")) + Chr(13)
            SQL = SQL + "       ORDER BY SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) DESC" + Chr(13)
            SQL = SQL + "      ) A" + Chr(13)
            SQL = SQL + " WHERE ROWNUM = 1"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CodigoReceita = MNull(TblCons("CodigoReceita"))
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   UF      = " + MSqlStr(TblConsDebito("Uf"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                SQL = " UPDATE LivSaldoApuDifal SET" + Chr(13)
                SQL = SQL + " TotDebitos = " + MSqlNum(TblConsDebito("VrDebito")) + "," + Chr(13)
                SQL = SQL + " TotDebFcp = " + MSqlNum(TblConsDebito("VrFecp")) + "," + Chr(13)
                SQL = SQL + " Recolhimento = " + MSqlNum(VrRecolhimento) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   UF      = " + MSqlStr(TblConsDebito("Uf"))
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = " INSERT INTO  LivSaldoApuDifal (" + Chr(13)
                SQL = SQL + " Empresa            , " + Chr(13)
                SQL = SQL + " MesAno             , " + Chr(13)
                SQL = SQL + " UF                 , " + Chr(13)
                SQL = SQL + " CodigoReceita      , " + Chr(13)
                SQL = SQL + " SldCredAnt         , " + Chr(13)
                SQL = SQL + " TotDebitos         , " + Chr(13)
                SQL = SQL + " OutDeb             , " + Chr(13)
                SQL = SQL + " TotDebFcp          , " + Chr(13)
                SQL = SQL + " TotCreditos        , " + Chr(13)
                SQL = SQL + " OutCred            , " + Chr(13)
                SQL = SQL + " TotCredFcp         , " + Chr(13)
                SQL = SQL + " SldDevAnt          , " + Chr(13)
                SQL = SQL + " Deducoes           , " + Chr(13)
                SQL = SQL + " Recolhimento       , " + Chr(13)
                SQL = SQL + " SldCredTransportar , " + Chr(13)
                SQL = SQL + " DebEspecial        , " + Chr(13)
                SQL = SQL + " SldDevTransportar ) " + Chr(13)
                SQL = SQL + " VALUES             ( " + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)               'Empresa
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)  'MesAno
                SQL = SQL + MSqlStr(TblConsDebito("Uf")) + ", " + Chr(13)                 'UF
                SQL = SQL + MSqlStr(CodigoReceita) + ", " + Chr(13)                       'CodigoReceita
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'SldCredAnt
                SQL = SQL + MSqlNum(TblConsDebito("VrDebito")) + ", " + Chr(13)           'TotDebitos
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'OutDeb
                SQL = SQL + MSqlNum(TblConsDebito("VrFecp")) + ", " + Chr(13)             'TotDebFcp
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotCreditos
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'OutCred
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotCredFcp
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'SldDevAnt
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'Deducoes
                SQL = SQL + MSqlNum(VrRecolhimento) + ", " + Chr(13)                      'Recolhimento
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'SldCredTransportar
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'DebEspecial
                SQL = SQL + MSqlNum(0) + ") " + Chr(13)                                   'SldDevTransportar
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblCons = Nothing
            TblConsDebito.MoveNext
        Wend
    End If
    Set TblConsDebito = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(MDataAnt(TblWorkEmp("Data"))) + Chr(13)
    Set TblConsAnterior = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsAnterior.EOF) Then
        TblConsAnterior.MoveFirst
        While Not (TblConsAnterior.EOF)
            '********************************************************************************************************************
            SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno  = " + MSqlStr(TblWorkEmp("Data")) + Chr(13)
            SQL = SQL + " AND   UF      = " + MSqlStr(TblConsAnterior("Uf"))
            Set TblConsAtual = AbreTabela.SqlSELECT(SQL)
            If TblConsAtual.EOF Then
                '****************************************************************************************************************
                SldDevedor = 0
                SldDevedor = SldDevedor + TblConsAnterior("SldDevAnt")
                SldDevedor = SldDevedor + TblConsAnterior("TotDebitos")
                SldDevedor = SldDevedor + TblConsAnterior("OutDeb")
                SldDevedor = SldDevedor + TblConsAnterior("TotDebFcp")
                SldDevedor = SldDevedor + TblConsAnterior("DebEspecial")
                SldDevedor = SldDevedor - TblConsAnterior("SldCredAnt")
                SldDevedor = SldDevedor - TblConsAnterior("TotCreditos")
                SldDevedor = SldDevedor - TblConsAnterior("OutCred")
                SldDevedor = SldDevedor - TblConsAnterior("TotCredFcp")
                SldDevedor = SldDevedor - TblConsAnterior("Recolhimento")
                '****************************************************************************************************************
                If SldDevedor < 0 Then
                    SldCredor = 0
                    SldCredTransportar = 0
                    SldDevedor = SldDevedor
                Else
                    SldCredor = Abs(SldDevedor)
                    SldCredTransportar = Abs(SldDevedor)
                    SldDevedor = 0
                End If
                '****************************************************************************************************************
                SQL = " INSERT INTO  LivSaldoApuDifal (" + Chr(13)
                SQL = SQL + " Empresa            , " + Chr(13)
                SQL = SQL + " MesAno             , " + Chr(13)
                SQL = SQL + " UF                 , " + Chr(13)
                SQL = SQL + " CodigoReceita      , " + Chr(13)
                SQL = SQL + " SldCredAnt         , " + Chr(13)
                SQL = SQL + " TotDebitos         , " + Chr(13)
                SQL = SQL + " OutDeb             , " + Chr(13)
                SQL = SQL + " TotDebFcp          , " + Chr(13)
                SQL = SQL + " TotCreditos        , " + Chr(13)
                SQL = SQL + " OutCred            , " + Chr(13)
                SQL = SQL + " TotCredFcp         , " + Chr(13)
                SQL = SQL + " SldDevAnt          , " + Chr(13)
                SQL = SQL + " Deducoes           , " + Chr(13)
                SQL = SQL + " Recolhimento       , " + Chr(13)
                SQL = SQL + " SldCredTransportar , " + Chr(13)
                SQL = SQL + " DebEspecial        , " + Chr(13)
                SQL = SQL + " SldDevTransportar  ) " + Chr(13)
                SQL = SQL + " VALUES             ( " + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)               'Empresa
                SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)  'MesAno
                SQL = SQL + MSqlStr(TblConsAnterior("Uf")) + ", " + Chr(13)               'UF
                SQL = SQL + MSqlStr(TblConsAnterior("CodigoReceita")) + ", " + Chr(13)    'CodigoReceita
                SQL = SQL + MSqlNum(SldCredor) + ", " + Chr(13)                           'SldCredAnt
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotDebitos
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'OutDeb
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotDebFcp
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotCreditos
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'OutCred
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'TotCredFcp
                SQL = SQL + MSqlNum(SldDevedor) + ", " + Chr(13)                          'SldDevAnt
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'Deducoes
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'Recolhimento
                SQL = SQL + MSqlNum(SldCredTransportar) + ", " + Chr(13)                  'SldCredTransportar
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                   'DebEspecial
                SQL = SQL + MSqlNum(0) + ") " + Chr(13)                                   'SldDevTransportar
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblConsAtual = Nothing
            TblConsAnterior.MoveNext
        Wend
    End If
    Set TblConsAtual = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    Set TblConsAtual = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsAtual.EOF) Then
        TblConsAtual.MoveFirst
        While Not (TblConsAtual.EOF)
            SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno  = " + MSqlStr(MDataAnt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND   UF      = " + MSqlStr(TblConsAtual("Uf"))
            Set TblConsAnterior = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsAnterior.EOF) Then
                SldDevedor = 0
                SldDevedor = SldDevedor + TblConsAnterior("SldDevAnt")
                SldDevedor = SldDevedor + TblConsAnterior("TotDebitos")
                SldDevedor = SldDevedor + TblConsAnterior("OutDeb")
                SldDevedor = SldDevedor + TblConsAnterior("TotDebFcp")
                SldDevedor = SldDevedor + TblConsAnterior("DebEspecial")
                SldDevedor = SldDevedor - TblConsAnterior("SldCredAnt")
                SldDevedor = SldDevedor - TblConsAnterior("TotCreditos")
                SldDevedor = SldDevedor - TblConsAnterior("OutCred")
                SldDevedor = SldDevedor - TblConsAnterior("TotCredFcp")
                SldDevedor = SldDevedor - TblConsAnterior("Deducoes")
                SldDevedor = SldDevedor - TblConsAnterior("Recolhimento")
            Else
                SldDevedor = 0
            End If
            '********************************************************************************************************************
            If SldDevedor <= 0 Then
                SldCredTransportar = Abs(SldDevedor)
                SldDevTransportar = 0
            Else
                SldCredTransportar = 0
                SldDevTransportar = SldDevedor
            End If
            '********************************************************************************************************************
            SQL = " UPDATE LivSaldoApuDifal SET" + Chr(13)
            SQL = SQL + " SldCredTransportar = " + MSqlNum(SldCredTransportar) + "," + Chr(13)
            SQL = SQL + " SldDevTransportar = " + MSqlNum(SldDevTransportar) + " " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno  = " + MSqlStr(MDataAnt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND   UF      = " + MSqlStr(TblConsAtual("Uf"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SldCredAnt = SldCredTransportar
            TotDebitos = TblConsAtual("TotDebitos")
            OutDeb = TblConsAtual("OutDeb")
            TotDebFcp = TblConsAtual("TotDebFcp")
            TotCreditos = TblConsAtual("TotCreditos")
            OutCred = TblConsAtual("OutCred")
            TotCredFcp = TblConsAtual("TotCredFcp")
            SldDevAnt = SldDevTransportar
            Deducoes = TblConsAtual("Deducoes")
            Recolhimento = TblConsAtual("Recolhimento")
            DebEspecial = TblConsAtual("DebEspecial")
            '********************************************************************************************************************
            SldDevedor = 0
            SldDevedor = SldDevedor + SldDevAnt
            SldDevedor = SldDevedor + TotDebitos
            SldDevedor = SldDevedor + OutDeb
            SldDevedor = SldDevedor + TotDebFcp
            SldDevedor = SldDevedor + DebEspecial
            SldDevedor = SldDevedor - SldCredAnt
            SldDevedor = SldDevedor - TotCreditos
            SldDevedor = SldDevedor - OutCred
            SldDevedor = SldDevedor - TotCredFcp
            SldDevedor = SldDevedor - Deducoes
            SldDevedor = SldDevedor - Recolhimento
            '********************************************************************************************************************
            If SldDevedor <= 0 Then
                SldCredTransportar = Abs(SldDevedor)
                SldDevTransportar = 0
            Else
                SldCredTransportar = 0
                SldDevTransportar = SldDevedor
            End If
            '********************************************************************************************************************
            SQL = " UPDATE LivSaldoApuDifal SET" + Chr(13)
            SQL = SQL + "SldCredAnt = " + MSqlNum(SldCredAnt) + "," + Chr(13)
            SQL = SQL + "TotDebitos = " + MSqlNum(TotDebitos) + "," + Chr(13)
            SQL = SQL + "OutDeb = " + MSqlNum(OutDeb) + "," + Chr(13)
            SQL = SQL + "TotDebFcp = " + MSqlNum(TotDebFcp) + "," + Chr(13)
            SQL = SQL + "TotCreditos = " + MSqlNum(TotCreditos) + "," + Chr(13)
            SQL = SQL + "OutCred = " + MSqlNum(OutCred) + "," + Chr(13)
            SQL = SQL + "SldDevAnt = " + MSqlNum(SldDevAnt) + "," + Chr(13)
            SQL = SQL + "Deducoes = " + MSqlNum(Deducoes) + "," + Chr(13)
            SQL = SQL + "Recolhimento = " + MSqlNum(Recolhimento) + "," + Chr(13)
            SQL = SQL + "SldCredTransportar = " + MSqlNum(SldCredTransportar) + "," + Chr(13)
            SQL = SQL + "DebEspecial = " + MSqlNum(DebEspecial) + "," + Chr(13)
            SQL = SQL + "SldDevtransportar = " + MSqlNum(SldDevTransportar) + " " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno  = " + MSqlStr(TblConsAtual("MesAno")) + Chr(13)
            SQL = SQL + " AND   UF      = " + MSqlStr(TblConsAtual("Uf"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblConsAtual.MoveNext
        Wend
    End If
    Set TblConsAtual = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "Sucesso ...", , "Atenção !!!"
    Me.Show: DoEvents
    '****************************************************************************************************************************
    CmdFiltrar.Enabled = True
    CmdGravarOk.Enabled = True
    CmdImpOk.Enabled = True
    CmdImpCancel.Enabled = True
    '****************************************************************************************************************************
    TxtUf.SetFocus
End Sub
Private Sub TxtUf_Click()
    TxtCodigoReceita.SetFocus
End Sub
Private Sub TxtUF_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUF_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUF_LostFocus()
    TxtUf.BackColor = &H80000005
    MensStatusBar ""
    Ler_Tabela
End Sub
Private Sub TxtCodigoReceita_GotFocus()
    TxtCodigoReceita.SelStart = 0
    TxtCodigoReceita.SelLength = Len(TxtCodigoReceita)
    TxtCodigoReceita.BackColor = &H80000016
End Sub
Private Sub TxtCodigoReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigoReceita_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtCodigoReceita_LostFocus()
    TxtCodigoReceita.BackColor = &H80000005
    If Len(TxtCodigoReceita) <> 0 Then
        If Len(TxtCodigoReceita) = 0 Then TxtCodigoReceita.SetFocus
    End If
End Sub
Private Sub TxtSldCredAnt_GotFocus()
    TxtSldCredAnt.SelStart = 0
    TxtSldCredAnt.SelLength = Len(TxtSldCredAnt)
    TxtSldCredAnt.BackColor = &H80000016
End Sub
Private Sub TxtSldCredAnt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSldCredAnt_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSldCredAnt_LostFocus()
    TxtSldCredAnt.BackColor = &H80000005
    TxtSldCredAnt = MVal(TxtSldCredAnt)
    If Len(TxtSldCredAnt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSldCredAnt: Mascara: TxtSldCredAnt = MascRet
        ImpostoSaiIcms = TxtSldCredAnt
        Calcular
    End If
End Sub
Private Sub TxtTotDebitos_GotFocus()
    TxtTotDebitos.SelStart = 0
    TxtTotDebitos.SelLength = Len(TxtTotDebitos)
    TxtTotDebitos.BackColor = &H80000016
End Sub
Private Sub TxtTotDebitos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTotDebitos_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotDebitos_LostFocus()
    TxtTotDebitos.BackColor = &H80000005
    TxtTotDebitos = MVal(TxtTotDebitos)
    If Len(TxtTotDebitos) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtTotDebitos: Mascara: TxtTotDebitos = MascRet
        ImpostoSaiIcms = TxtTotDebitos
        Calcular
    End If
End Sub
Private Sub TxtOutDeb_GotFocus()
    TxtOutDeb.SelStart = 0
    TxtOutDeb.SelLength = Len(TxtOutDeb)
    TxtOutDeb.BackColor = &H80000016
End Sub
Private Sub TxtOutDeb_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutDeb_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutDeb_LostFocus()
    TxtOutDeb.BackColor = &H80000005
    TxtOutDeb = MVal(TxtOutDeb)
    If Len(TxtOutDeb) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtOutDeb: Mascara: TxtOutDeb = MascRet
        ImpostoSaiIcms = TxtOutDeb
        Calcular
    End If
End Sub
Private Sub TxtTotDebFcp_GotFocus()
    TxtTotDebFcp.SelStart = 0
    TxtTotDebFcp.SelLength = Len(TxtTotDebFcp)
    TxtTotDebFcp.BackColor = &H80000016
End Sub
Private Sub TxtTotDebFcp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTotDebFcp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotDebFcp_LostFocus()
    TxtTotDebFcp.BackColor = &H80000005
    TxtTotDebFcp = MVal(TxtTotDebFcp)
    If Len(TxtTotDebFcp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtTotDebFcp: Mascara: TxtTotDebFcp = MascRet
        ImpostoSaiIcms = TxtTotDebFcp
        Calcular
    End If
End Sub
Private Sub TxtTotCreditos_GotFocus()
    TxtTotCreditos.SelStart = 0
    TxtTotCreditos.SelLength = Len(TxtTotCreditos)
    TxtTotCreditos.BackColor = &H80000016
End Sub
Private Sub TxtTotCreditos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTotCreditos_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotCreditos_LostFocus()
    TxtTotCreditos.BackColor = &H80000005
    TxtTotCreditos = MVal(TxtTotCreditos)
    If Len(TxtTotCreditos) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtTotCreditos: Mascara: TxtTotCreditos = MascRet
        ImpostoSaiIcms = TxtTotCreditos
        Calcular
    End If
End Sub
Private Sub TxtOutCred_GotFocus()
    TxtOutCred.SelStart = 0
    TxtOutCred.SelLength = Len(TxtOutCred)
    TxtOutCred.BackColor = &H80000016
End Sub
Private Sub TxtOutCred_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutCred_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutCred_LostFocus()
    TxtOutCred.BackColor = &H80000005
    TxtOutCred = MVal(TxtOutCred)
    If Len(TxtOutCred) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtOutCred: Mascara: TxtOutCred = MascRet
        ImpostoSaiIcms = TxtOutCred
        Calcular
    End If
End Sub
Private Sub TxtTotCredFcp_GotFocus()
    TxtTotCredFcp.SelStart = 0
    TxtTotCredFcp.SelLength = Len(TxtTotCredFcp)
    TxtTotCredFcp.BackColor = &H80000016
End Sub
Private Sub TxtTotCredFcp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTotCredFcp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotCredFcp_LostFocus()
    TxtTotCredFcp.BackColor = &H80000005
    TxtTotCredFcp = MVal(TxtTotCredFcp)
    If Len(TxtTotCredFcp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtTotCredFcp: Mascara: TxtTotCredFcp = MascRet
        ImpostoSaiIcms = TxtTotCredFcp
        Calcular
    End If
End Sub
Private Sub TxtSldDevAnt_GotFocus()
    TxtSldDevAnt.SelStart = 0
    TxtSldDevAnt.SelLength = Len(TxtSldDevAnt)
    TxtSldDevAnt.BackColor = &H80000016
End Sub
Private Sub TxtSldDevAnt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSldDevAnt_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSldDevAnt_LostFocus()
    TxtSldDevAnt.BackColor = &H80000005
    TxtSldDevAnt = MVal(TxtSldDevAnt)
    If Len(TxtSldDevAnt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSldDevAnt: Mascara: TxtSldDevAnt = MascRet
        ImpostoSaiIcms = TxtSldDevAnt
        Calcular
    End If
End Sub
Private Sub TxtDeducoes_GotFocus()
    TxtDeducoes.SelStart = 0
    TxtDeducoes.SelLength = Len(TxtDeducoes)
    TxtDeducoes.BackColor = &H80000016
End Sub
Private Sub TxtDeducoes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDeducoes_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDeducoes_LostFocus()
    TxtDeducoes.BackColor = &H80000005
    TxtDeducoes = MVal(TxtDeducoes)
    If Len(TxtDeducoes) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDeducoes: Mascara: TxtDeducoes = MascRet
        ImpostoSaiIcms = TxtDeducoes
        Calcular
    End If
End Sub
Private Sub TxtRecolhimento_GotFocus()
    TxtRecolhimento.SelStart = 0
    TxtRecolhimento.SelLength = Len(TxtRecolhimento)
    TxtRecolhimento.BackColor = &H80000016
End Sub
Private Sub TxtRecolhimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRecolhimento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRecolhimento_LostFocus()
    TxtRecolhimento.BackColor = &H80000005
    TxtRecolhimento = MVal(TxtRecolhimento)
    If Len(TxtRecolhimento) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtRecolhimento: Mascara: TxtRecolhimento = MascRet
        ImpostoSaiIcms = TxtRecolhimento
        Calcular
    End If
End Sub
Private Sub TxtSldCredTransportar_GotFocus()
    TxtSldCredTransportar.SelStart = 0
    TxtSldCredTransportar.SelLength = Len(TxtSldCredTransportar)
    TxtSldCredTransportar.BackColor = &H80000016
End Sub
Private Sub TxtSldCredTransportar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSldCredTransportar_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSldCredTransportar_LostFocus()
    TxtSldCredTransportar.BackColor = &H80000005
    TxtSldCredTransportar = MVal(TxtSldCredTransportar)
    If Len(TxtSldCredTransportar) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSldCredTransportar: Mascara: TxtSldCredTransportar = MascRet
        ImpostoSaiIcms = TxtSldCredTransportar
        Calcular
    End If
End Sub
Private Sub TxtDebEspecial_GotFocus()
    TxtDebEspecial.SelStart = 0
    TxtDebEspecial.SelLength = Len(TxtDebEspecial)
    TxtDebEspecial.BackColor = &H80000016
End Sub
Private Sub TxtDebEspecial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebEspecial_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdGravarOk.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebEspecial_LostFocus()
    TxtDebEspecial.BackColor = &H80000005
    TxtDebEspecial = MVal(TxtDebEspecial)
    If Len(TxtDebEspecial) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDebEspecial: Mascara: TxtDebEspecial = MascRet
        ImpostoSaiIcms = TxtDebEspecial
        Calcular
    End If
End Sub
Private Sub Calcular()
    SldDevedor = 0
    SldDevedor = SldDevedor + MVal(TxtSldDevAnt)
    SldDevedor = SldDevedor + MVal(TxtTotDebitos)
    SldDevedor = SldDevedor + MVal(TxtOutDeb)
    SldDevedor = SldDevedor + MVal(TxtTotDebFcp)
    SldDevedor = SldDevedor + MVal(TxtDebEspecial)
    SldDevedor = SldDevedor - MVal(TxtSldCredAnt)
    SldDevedor = SldDevedor - MVal(TxtTotCreditos)
    SldDevedor = SldDevedor - MVal(TxtOutCred)
    SldDevedor = SldDevedor - MVal(TxtTotCredFcp)
    SldDevedor = SldDevedor - MVal(TxtDeducoes)
    SldDevedor = SldDevedor - MVal(TxtRecolhimento)
    '********************************************************************************************************************
    SldDevedor = Round(SldDevedor, 2)
    '********************************************************************************************************************
    If SldDevedor <= 0 Then
        TxtSldCredTransportar = PFormat(Abs(SldDevedor), "999999999999#,##")
        LblSldDevedorTransportar = PFormat(0, "999999999999#,##")
    Else
        TxtSldCredTransportar = PFormat(0, "999999999999#,##")
        LblSldDevedorTransportar = PFormat(SldDevedor, "999999999999#,##")
    End If
End Sub
Private Sub LimpaCampos()
    TxtUf.Clear
    CarregarUf
    TxtCodigoReceita = ""
    TxtSldCredAnt = "0,00"
    TxtTotDebitos = "0,00"
    TxtOutDeb = "0,00"
    TxtTotDebFcp = "0,00"
    TxtTotCreditos = "0,00"
    TxtOutCred = "0,00"
    TxtTotCredFcp = "0,00"
    TxtSldDevAnt = "0,00"
    TxtDeducoes = "0,00"
    TxtRecolhimento = "0,00"
    TxtSldCredTransportar = "0,00"
    TxtDebEspecial = "0,00"
    LblSldDevedorTransportar = "0,00"
End Sub
Private Sub Ler_Tabela()
    If Trim(TxtUf) = "" Then Exit Sub
    '*******************************************************
    SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   UF      = " + MSqlStr(TxtUf)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '*******************************************************
    If Not (TblCons.EOF) Then
        TxtCodigoReceita = MNull(TblCons("CodigoReceita"))
        TxtSldCredAnt = PFormat(TblCons("SldCredAnt"), "999999999999#,##")
        TxtTotDebitos = PFormat(TblCons("TotDebitos"), "999999999999#,##")
        TxtOutDeb = PFormat(TblCons("OutDeb"), "999999999999#,##")
        TxtTotDebFcp = PFormat(TblCons("TotDebFcp"), "999999999999#,##")
        TxtTotCreditos = PFormat(TblCons("TotCreditos"), "999999999999#,##")
        TxtOutCred = PFormat(TblCons("OutCred"), "999999999999#,##")
        TxtTotCredFcp = PFormat(TblCons("TotCredFcp"), "999999999999#,##")
        TxtSldDevAnt = PFormat(TblCons("SldDevAnt"), "999999999999#,##")
        TxtDeducoes = PFormat(TblCons("Deducoes"), "999999999999#,##")
        TxtRecolhimento = PFormat(TblCons("Recolhimento"), "999999999999#,##")
        TxtSldCredTransportar = PFormat(TblCons("SldCredTransportar"), "999999999999#,##")
        TxtDebEspecial = PFormat(TblCons("DebEspecial"), "999999999999#,##")
    Else
        '*******************************************************
        MsgBox "Sem Movimento ou" + Chr(13) + "Sem Importação", vbExclamation, "Atenção !!!"
        '*******************************************************
        TxtSldCredAnt = PFormat(0, "999999999999#,##")
        TxtTotDebitos = PFormat(0, "999999999999#,##")
        TxtOutDeb = PFormat(0, "999999999999#,##")
        TxtTotDebFcp = PFormat(0, "999999999999#,##")
        TxtTotCreditos = PFormat(0, "999999999999#,##")
        TxtOutCred = PFormat(0, "999999999999#,##")
        TxtTotCredFcp = PFormat(0, "999999999999#,##")
        TxtSldDevAnt = PFormat(0, "999999999999#,##")
        TxtDeducoes = PFormat(0, "999999999999#,##")
        TxtRecolhimento = PFormat(0, "999999999999#,##")
        TxtSldCredTransportar = PFormat(0, "999999999999#,##")
        TxtDebEspecial = PFormat(0, "999999999999#,##")
    End If
    '*******************************************************
    Set TblCons = Nothing
    '*******************************************************
    Calcular
End Sub
Private Sub CmdGravarOk_Click()
    If Trim(TxtUf) = "" Then
        TxtUf.SetFocus
        Exit Sub
    End If
    If Trim(TxtCodigoReceita) = "" Then
        TxtCodigoReceita.SetFocus
        Exit Sub
    End If
    '*******************************************************
    SQL = " DELETE LivSaldoApuDifal" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   UF      = " + MSqlStr(TxtUf)
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    SQL = " INSERT INTO  LivSaldoApuDifal (" + Chr(13)
    SQL = SQL + " Empresa            , " + Chr(13)
    SQL = SQL + " MesAno             , " + Chr(13)
    SQL = SQL + " UF                 , " + Chr(13)
    SQL = SQL + " CodigoReceita                 , " + Chr(13)
    SQL = SQL + " SldCredAnt         , " + Chr(13)
    SQL = SQL + " TotDebitos         , " + Chr(13)
    SQL = SQL + " OutDeb             , " + Chr(13)
    SQL = SQL + " TotDebFcp          , " + Chr(13)
    SQL = SQL + " TotCreditos        , " + Chr(13)
    SQL = SQL + " OutCred            , " + Chr(13)
    SQL = SQL + " TotCredFcp         , " + Chr(13)
    SQL = SQL + " SldDevAnt          , " + Chr(13)
    SQL = SQL + " Deducoes           , " + Chr(13)
    SQL = SQL + " Recolhimento       , " + Chr(13)
    SQL = SQL + " SldCredTransportar , " + Chr(13)
    SQL = SQL + " DebEspecial        , " + Chr(13)
    SQL = SQL + " SldDevTransportar ) " + Chr(13)
    SQL = SQL + " VALUES             ( " + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
    SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)
    SQL = SQL + MSqlStr(TxtUf) + ", " + Chr(13)
    SQL = SQL + MSqlStr(TxtCodigoReceita) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtSldCredAnt) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtTotDebitos) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtOutDeb) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtTotDebFcp) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtTotCreditos) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtOutCred) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtTotCredFcp) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtSldDevAnt) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtDeducoes) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtRecolhimento) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtSldCredTransportar) + ", " + Chr(13)
    SQL = SQL + MSqlNum(TxtDebEspecial) + ", " + Chr(13)
    SQL = SQL + MSqlNum(LblSldDevedorTransportar) + ") " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    Me.Hide
    MsgBox "Gravado com Sucesso ...", vbExclamation, "Atenção  ! ! !"
    Me.Show: DoEvents
    '*******************************************************
    LimpaCampos
    '*******************************************************
    TxtUf.SetFocus
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    '*******************************************************
    SQL = " DROP TABLE LivSaldoApuDifalRel" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    SQL = " CREATE TABLE LivSaldoApuDifalRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM LivSaldoApuDifal" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "LivApuDifal.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório de Cadastro de CadMunicipio"
    Imprimir.Action = 1
    '*******************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


