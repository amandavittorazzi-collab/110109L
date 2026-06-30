VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelPisCofins 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios Diversos de Livros Fiscais Pis e Cofins"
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
   Icon            =   "FrmLivRelPisCofins.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin VB.CommandButton CmdEmpresaTodas 
      BackColor       =   &H80000002&
      Height          =   350
      Left            =   7560
      Picture         =   "FrmLivRelPisCofins.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   2880
      Width           =   350
   End
   Begin VB.CommandButton CmdEmpresaNenhum 
      BackColor       =   &H80000002&
      Height          =   350
      Left            =   7920
      Picture         =   "FrmLivRelPisCofins.frx":04D4
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   2880
      Width           =   350
   End
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   50
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
      _ExtentY        =   11201
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.76
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.Frame Frame3 
         Height          =   495
         Left            =   120
         TabIndex        =   24
         Top             =   3210
         Width           =   4400
         Begin VB.OptionButton OptIcms 
            Caption         =   "Sem Icms"
            Height          =   255
            Index           =   1
            Left            =   2460
            TabIndex        =   26
            Top             =   150
            Width           =   1335
         End
         Begin VB.OptionButton OptIcms 
            Caption         =   "Com Icms"
            Height          =   255
            Index           =   0
            Left            =   510
            TabIndex        =   25
            Top             =   150
            Value           =   -1  'True
            Width           =   1335
         End
      End
      Begin VB.Frame Frame2 
         Height          =   645
         Left            =   120
         TabIndex        =   5
         Top             =   4050
         Width           =   4400
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Ecf"
            Height          =   225
            Index           =   4
            Left            =   3510
            TabIndex        =   10
            Top             =   150
            Value           =   1  'Checked
            Width           =   625
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Dev.a Fornecedores"
            Height          =   225
            Index           =   3
            Left            =   1650
            TabIndex        =   9
            Top             =   360
            Value           =   1  'Checked
            Width           =   1785
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Faturamento "
            Height          =   225
            Index           =   2
            Left            =   1650
            TabIndex        =   8
            Top             =   150
            Value           =   1  'Checked
            Width           =   1305
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Dev.Clientes"
            Height          =   225
            Index           =   1
            Left            =   120
            TabIndex        =   7
            Top             =   360
            Value           =   1  'Checked
            Width           =   1365
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Compras/Desp"
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   6
            Top             =   150
            Value           =   1  'Checked
            Width           =   1400
         End
      End
      Begin VB.TextBox TxtUltPagina 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2310
         MaxLength       =   10
         TabIndex        =   4
         Top             =   3780
         Width           =   1200
      End
      Begin VB.Frame Frame1 
         Height          =   6100
         Left            =   4620
         TabIndex        =   16
         Top             =   180
         Width           =   6705
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2160
            Left            =   800
            Sorted          =   -1  'True
            TabIndex        =   18
            Top             =   450
            Width           =   5000
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2160
            Left            =   800
            Sorted          =   -1  'True
            TabIndex        =   20
            Top             =   3390
            Width           =   5000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   800
            TabIndex        =   17
            Top             =   240
            Width           =   4995
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   800
            TabIndex        =   19
            Top             =   3150
            Width           =   4995
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   4380
         Top             =   6060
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
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   450
         Left            =   3090
         TabIndex        =   23
         ToolTipText     =   "Sair"
         Top             =   5800
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelPisCofins.frx":069E
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   450
         Left            =   120
         TabIndex        =   21
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5800
         Width           =   1400
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelPisCofins.frx":09B8
      End
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   120
         TabIndex        =   11
         Top             =   5100
         Width           =   4400
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   1058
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
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   13
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   15
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   195
            Left            =   240
            TabIndex        =   12
            Top             =   210
            Width           =   705
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   14
            Top             =   200
            Width           =   105
         End
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   3015
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4400
         _Version        =   65536
         _ExtentX        =   7761
         _ExtentY        =   5318
         _StockProps     =   14
         Caption         =   "OPÇÕES DE RELATÓRIOS"
         ForeColor       =   128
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
         Font3D          =   1
         Begin VB.ListBox ListaRelatorio 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2535
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4200
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   150
         Top             =   4830
         Visible         =   0   'False
         Width           =   4395
         _ExtentX        =   7752
         _ExtentY        =   450
         BackColor       =   12632256
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmLivRelPisCofins.frx":0CD2
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSCommand CmdExcelOk 
         Height          =   450
         Left            =   1590
         TabIndex        =   22
         ToolTipText     =   "Gerar arquivo Csv"
         Top             =   5800
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelPisCofins.frx":0CEE
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         Height          =   210
         Left            =   990
         TabIndex        =   3
         Top             =   3810
         Width           =   1185
      End
   End
End
Attribute VB_Name = "FrmLivRelPisCofins"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Codigo As String
Dim Lista As String
Dim RedutorIni As String
Dim RedutorFim As String
Dim RelRpt(26) As String
Dim RelTitulo(26) As String
Dim Opcao As Integer
Dim Empresa As String
Dim Consolidado As Boolean
'*********************************************************************************************************************************
Dim ExcelOk As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    Me.Show
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    TxtDatMin = MascRet
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '****************************************************************************************************************************
    Relatorios
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If TblCons("Codigo") = TblWorkEmp("Empresa") Then
            ListaEmpresaSelecionado.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        Else
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivPagina"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivPagina (Empresa VARCHAR2(2) ,Pagina NUMBER(3))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To 99
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_LivPagina VALUES(" + MSqlStr(MFormat(A, "##")) + "," + MSqlNum("0") + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    TxtUltPagina = "1"
    '****************************************************************************************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    If ArquivExiste(Arq) Then Kill Arq
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, MLeftSt("Titulo", 40) + "NomedoRpt"
    Print #1, MLeftSt("Conf.Pis e Cofins Analítico", 40) + "LivConfPisCofins.rpt"
    Print #1, MLeftSt("Conf.Pis e Cofins Analítico-Produto", 40) + "LivConfPisCofinsProd.rpt"
    Print #1, MLeftSt("Conf.Pis e Cofins Sintético", 40) + "LivConfPisCofinsSint.rpt"
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
    Open Arq For Input As #1
    '****************************************************************************************************************************
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
End Sub
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo + "         " + ListaRelatorio.List(ListaRelatorio.ListIndex)
    TxtUltPagina = "1"
    '****************************************************************************************************************************
    SQL = "UPDATE  " + "T" + UsuarioCodigo + "_LivPagina  SET Pagina = " + MSqlStr("0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpOK_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox UCase("Selecione pelo menos uma Empresa"), vbCritical, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    Okk = False
    For A = 0 To 4
        If ChkTipo(A).Value = 1 Then Okk = True: Exit For
    Next A
    If Okk = False Then
        MsgBox UCase("Selecione um Tipo de Tabela"), vbCritical, "Atenção   !!!"
        ChkTipo(0).SetFocus
        Exit Sub
    End If
    ExcelOk = False
    Gerar
End Sub
Private Sub CmdExcelOk_Click()
    ExcelOk = True
    GerarExcel
End Sub
Private Sub GerarExcel()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp (" + Chr(13)
    SQL = SQL + "   Empresa       VARCHAR2(2)  NULL," + Chr(13)
    SQL = SQL + "   Tipo          VARCHAR2(1)  NULL," + Chr(13)
    SQL = SQL + "   Registro      VARCHAR2(16) NULL," + Chr(13)
    SQL = SQL + "   Documento     VARCHAR2(10) NULL," + Chr(13)
    SQL = SQL + "   Data          DATE         NULL," + Chr(13)
    SQL = SQL + "   DocumentoEsp  VARCHAR2(5)  NULL," + Chr(13)
    SQL = SQL + "   CFOP          VARCHAR2(4)  NULL," + Chr(13)
    SQL = SQL + "   DocumentoEmi  VARCHAR2(7)  NULL," + Chr(13)
    SQL = SQL + "   Razao         VARCHAR2(80) NULL," + Chr(13)
    SQL = SQL + "   CnpjCpf       VARCHAR2(20) NULL," + Chr(13)
    SQL = SQL + "   Produto       VARCHAR2(20) NULL," + Chr(13)
    SQL = SQL + "   Nome          VARCHAR2(40) NULL," + Chr(13)
    SQL = SQL + "   Total         NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   Icms          NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   Pis           NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   Cofins        NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   PisBase       NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   CofinsBase    NUMBER(16,4) NULL)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
   'ENTRADAS
    If ChkTipo(0).Value = 1 Then
        '*************************************************************************************************************************
        Me.Caption = "GERANDO ENTRADA...": DoEvents
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp" + Chr(13)
        SQL = SQL + " SELECT G.Empresa," + Chr(13)
        SQL = SQL + "        'E' AS Tipo," + Chr(13)
        SQL = SQL + "        G.Registro," + Chr(13)
        SQL = SQL + "        G.Documento," + Chr(13)
        SQL = SQL + "        G.Data," + Chr(13)
        SQL = SQL + "        G.DocumentoEspecie," + Chr(13)
        SQL = SQL + "        G.Cfop," + Chr(13)
        SQL = SQL + "        G.DocumentoEmitente," + Chr(13)
        SQL = SQL + "        F.Razao," + Chr(13)
        SQL = SQL + "        F.CnpjCpf," + Chr(13)
        SQL = SQL + "        P.Referencia," + Chr(13)
        SQL = SQL + "        P.Nome," + Chr(13)
        SQL = SQL + "        SUM(I.Total)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase)," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)" + Chr(13)
        SQL = SQL + "   FROM Estgems       G," + Chr(13)
        SQL = SQL + "        EstgemsItem   I," + Chr(13)
        SQL = SQL + "        CadFornecedor F," + Chr(13)
        SQL = SQL + "        CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + "    AND I.Registro = G.Registro" + Chr(13)
        SQL = SQL + "    AND G.Documentoemitente = F.Codigo" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
        SQL = SQL + "    AND P.Codigo = I.Produto" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "    AND G.TipoMovimento IN" + Chr(13)
        SQL = SQL + "            (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "    AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + " GROUP BY G.Empresa," + Chr(13)
        SQL = SQL + "          G.Registro," + Chr(13)
        SQL = SQL + "          G.Documento," + Chr(13)
        SQL = SQL + "          G.Data," + Chr(13)
        SQL = SQL + "          G.DocumentoEspecie," + Chr(13)
        SQL = SQL + "          G.Cfop," + Chr(13)
        SQL = SQL + "          G.DocumentoEmitente," + Chr(13)
        SQL = SQL + "          F.Razao," + Chr(13)
        SQL = SQL + "          F.CnpjCpf," + Chr(13)
        SQL = SQL + "          P.Referencia," + Chr(13)
        SQL = SQL + "          P.Nome" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
   'FATURAMENTO
    If ChkTipo(2).Value = 1 Then
        '*************************************************************************************************************************
        Me.Caption = "GERANDO FATURAMENTO...": DoEvents
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp" + Chr(13)
        SQL = SQL + " SELECT V.Empresa," + Chr(13)
        SQL = SQL + "        'F' AS Tipo," + Chr(13)
        SQL = SQL + "        V.Registro," + Chr(13)
        SQL = SQL + "        V.Nota," + Chr(13)
        SQL = SQL + "        V.DataPedido," + Chr(13)
        SQL = SQL + "        'FE' AS DocumentoEspecie," + Chr(13)
        SQL = SQL + "        V.Cfop," + Chr(13)
        SQL = SQL + "        V.Destinatario," + Chr(13)
        SQL = SQL + "        D.Nome," + Chr(13)
        SQL = SQL + "        D.Cnpjcpf," + Chr(13)
        SQL = SQL + "        P.Referencia," + Chr(13)
        SQL = SQL + "        P.Nome," + Chr(13)
        SQL = SQL + "        SUM(I.Total)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase)," + Chr(13)
        SQL = SQL + "        SUM(i.CofinsBase)" + Chr(13)
        SQL = SQL + "   FROM VendaPedido     V," + Chr(13)
        SQL = SQL + "        VendaPedidoItem I," + Chr(13)
        SQL = SQL + "        CadDestinatario D," + Chr(13)
        SQL = SQL + "        CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + "    AND V.Destinatario = D.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "    AND V.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "    AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY V.Empresa," + Chr(13)
        SQL = SQL + "          V.Registro," + Chr(13)
        SQL = SQL + "          V.Nota," + Chr(13)
        SQL = SQL + "          V.DataPedido," + Chr(13)
        SQL = SQL + "          V.Cfop," + Chr(13)
        SQL = SQL + "          V.Destinatario," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CnpjCpf," + Chr(13)
        SQL = SQL + "          P.Referencia," + Chr(13)
        SQL = SQL + "          P.Nome" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
   'ECF
    If ChkTipo(4).Value = 1 Then
        '*************************************************************************************************************************
        Me.Caption = "GERANDO ECF...": DoEvents
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp" + Chr(13)
        SQL = SQL + " SELECT V.Empresa," + Chr(13)
        SQL = SQL + "        'F' AS Tipo," + Chr(13)
        SQL = SQL + "        V.Registro," + Chr(13)
        SQL = SQL + "        V.ECF," + Chr(13)
        SQL = SQL + "        V.Data," + Chr(13)
        SQL = SQL + "        'ECF' AS DocumentoEspecie," + Chr(13)
        SQL = SQL + "        V.Cfop," + Chr(13)
        SQL = SQL + "        '0' AS Destinatario," + Chr(13)
        SQL = SQL + "        'CLIENTE FINAL' AS Nome," + Chr(13)
        SQL = SQL + "        NULL," + Chr(13)
        SQL = SQL + "        P.Referencia," + Chr(13)
        SQL = SQL + "        P.Nome," + Chr(13)
        SQL = SQL + "        SUM(I.Total)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase)," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)" + Chr(13)
        SQL = SQL + "   FROM VendaEcf          V," + Chr(13)
        SQL = SQL + "        VendaEcfCupomItem I," + Chr(13)
        SQL = SQL + "        VendaEcfCupom     E," + Chr(13)
        SQL = SQL + "        CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE V.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + "    AND I.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Cupom = E.Cupom" + Chr(13)
        SQL = SQL + "    AND I.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND E.Registro = V.Registro" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
        SQL = SQL + "    AND I.Total > 0" + Chr(13)
        SQL = SQL + "     AND E.Situacao = " + MSqlStr("00") + Chr(13)
        SQL = SQL + " GROUP BY V.Empresa," + Chr(13)
        SQL = SQL + "          V.Registro," + Chr(13)
        SQL = SQL + "          V.ECF," + Chr(13)
        SQL = SQL + "          V.Data," + Chr(13)
        SQL = SQL + "          V.Cfop," + Chr(13)
        SQL = SQL + "          P.Referencia," + Chr(13)
        SQL = SQL + "          P.Nome" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    Me.Caption = "GERANDO EXCEL ...": DoEvents
    '*****************************************************************************************************************************
    Arq = PastaLinner + "LivPisCofins.csv"
    Open Arq For Output As #1
    Print #1, MChrStr("Empresa"); ";";
    Print #1, MChrStr("Tipo"); ";";
    Print #1, MChrStr("Registro"); ";";
    Print #1, MChrStr("Documento"); ";";
    Print #1, MChrStr("Data"); ";";
    Print #1, MChrStr("DocumentoEsp"); ";";
    Print #1, MChrStr("Cfop"); ";";
    Print #1, MChrStr("DocumentoEmi"); ";";
    Print #1, MChrStr("Razao"); ";";
    Print #1, MChrStr("CnpjCpf"); ";";
    Print #1, MChrStr("Produto"); ";";
    Print #1, MChrStr("Descricao"); ";";
    Print #1, MChrStr("Total"); ";";
    Print #1, MChrStr("VrIcms"); ";";
    Print #1, MChrStr("PisBase"); ";";
    Print #1, MChrStr("Pis"); ";";
    Print #1, MChrStr("CofinsBase"); ";";
    Print #1, MChrStr("Cofins")
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp ORDER BY Data,Registro,Produto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Print #1, MChrStr(TblCons("Empresa")); ";";
            Print #1, MChrStr(TblCons("Tipo")); ";";
            Print #1, MChrStr(MSqlStr(TblCons("Registro"))); ";";
            Print #1, MChrStr(TblCons("Documento")); ";";
            Print #1, MChrStr(Format(TblCons("Data"), "DD/MM/YYYY")); ";";
            Print #1, MChrStr(TblCons("DocumentoEsp")); ";";
            Print #1, MChrStr(TblCons("Cfop")); ";";
            Print #1, MChrStr(TblCons("DocumentoEmi")); ";";
            Print #1, MChrStr(TblCons("Razao")); ";";
            Print #1, MChrStr(TblCons("CnpjCpf")); ";";
            Print #1, MChrStr(TblCons("Produto")); ";";
            Print #1, MChrStr(TblCons("Nome")); ";";
            Print #1, MChrStr(PFormat(TblCons("Total"), "9999999999#,##")); ";";
            Print #1, MChrStr(PFormat(TblCons("Icms"), "9999999999#,##")); ";";
            Print #1, MChrStr(PFormat(TblCons("PisBase"), "9999999999#,##")); ";";
            Print #1, MChrStr(PFormat(TblCons("Pis"), "9999999999#,##")); ";";
            Print #1, MChrStr(PFormat(TblCons("CofinsBase"), "9999999999#,##")); ";";
            Print #1, MChrStr(PFormat(TblCons("Cofins"), "9999999999#,##"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Close
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    MsgBox "GERADO ARQUIVO " + Chr(13) + Arq, vbInformation, "Atenção !!!"
    '*****************************************************************************************************************************
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
    '*****************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '*****************************************************************************************************************************
End Sub
Private Sub Gerar()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA VARCHAR2(2),"
    SQL = SQL + " PERIODO VARCHAR2(128),"
    SQL = SQL + " ICMS    VARCHAR2(128),"
    SQL = SQL + " CONSOLIDADO VARCHAR2(100),"
    SQL = SQL + " Pagina  NUMBER)"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Empresa = ""
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO,ICMS, Pagina)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + ","
        SQL = SQL + MSqlStr("PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ","
        If OptIcms(0).Value = True Then
            SQL = SQL + MSqlStr("VALORES COM ICMS") + ","
        Else
            SQL = SQL + MSqlStr("VALORES SEM ICMS") + ","
        End If
        SQL = SQL + TxtUltPagina + ")"
        Empresa = Empresa + Left(ListaEmpresaSelecionado.List(A), 2) + " "
        AbreTabela.SqlSELECT (SQL)
    Next A
    '*****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_WorkEmpObs SET Consolidado = " + MSqlStr(Empresa)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    If (Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) = "LIVCONFPISCOFINSSINT" Or Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) = "LIVCONFPISCOFINSSINTCONS") Then
        If Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) = "LIVCONFPISCOFINSSINTCONS" Then
            Consolidado = True
        Else
            Consolidado = False
        End If
        Me.Caption = "Gerando Relatorio ..."
        ProcessaTmpPisCofinsSint
        '*************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinRel " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTotRel " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinRel AS " + Chr(13)
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTotRel AS " + Chr(13)
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTotTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        GoTo 301
    End If
    If Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) = "LIVCONFPISCOFINS" Or Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) = "LIVCONFPISCOFINSPROD" Then
        Entrada = ChkTipo(0).Value
        DevCliente = ChkTipo(1).Value
        Faturamento = ChkTipo(2).Value
        Ecf = ChkTipo(4).Value
        Me.Caption = "Inserindo Notas e Itens ..."
        Call ProcessaTmpPisCofins(TxtDatMin, TxtDatMax, Mid(PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "R.Empresa"), 21), Mid(PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "R.EmpresaEntrada"), 28), Entrada, DevCliente, Faturamento, Ecf)
        '*************************************************************************************************************************
        Me.Caption = "Gerando Relatorio ..."
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaRel " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemRel " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaRel AS " + Chr(13)
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemRel AS " + Chr(13)
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        GoTo 301
    End If
    If Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) = "LIVCONFPISCOFINSSINT2" Or ExcelOk = True Then
        Me.Caption = "Gerando Relatorio ..."
        ProcessaTmpPisCofinsSint2
        '*************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSinteticoRel " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSinteticoTotRel " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSinteticoRel AS " + Chr(13)
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSinteticoTotRel AS " + Chr(13)
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivPisCofinsSint2TotTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        GoTo 301
    End If
    '*****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivPisCofinsRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM LivPisCofins" + Chr(13)
    SQL = SQL + " WHERE LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "LivPisCofins.Empresa") + Chr(13)
    If ChkTipo(0).Value = 0 Then
        SQL = SQL + "  AND" + Chr(13)
        SQL = SQL + "  LivPisCofins.Registro = " + MSqlStr("NENHUM")
    End If
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Criando Indice ..."
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX LivPisCofinsRel ON " + "T" + UsuarioCodigo + "_LivPisCofinsRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsApuRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE LivPisCofinsApuRel (" + Chr(13)
    SQL = SQL + "   Registro       VARCHAR2(10) NULL," + Chr(13)
    SQL = SQL + "   Empresa        VARCHAR2(2)  NULL," + Chr(13)
    SQL = SQL + "   PisBase        NUMBER(16,3) NULL," + Chr(13)
    SQL = SQL + "   PisImposto     NUMBER(16,3) NULL," + Chr(13)
    SQL = SQL + "   CofinsBase     NUMBER(16,3) NULL," + Chr(13)
    SQL = SQL + "   CofinsImposto  NUMBER(16,3) NULL," + Chr(13)
    SQL = SQL + "   Tributado      NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   Isento         NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   St             NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   ValorContabil  NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   VrIcms         NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   Ipi            NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   IcmsSt         NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   Outras         NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   RegLancto      VARCHAR2(8)  NULL," + Chr(13)
    SQL = SQL + "   Cfop           VARCHAR2(4)  NULL," + Chr(13)
    SQL = SQL + "   TipoMovimento  VARCHAR2(3)  NULL," + Chr(13)
    SQL = SQL + "   Data           DATE         NULL,  " + Chr(13)
    SQL = SQL + "   Tipo           VARCHAR2(20)  NULL)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivPisCofinsApuRel_Rg  ON LivPisCofinsApuRel (Registro)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivPisCofinsApuRel_Id  ON LivPisCofinsApuRel (Id)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If ChkTipo(0).Value = 1 Then
        SQL = " INSERT INTO LivPisCofinsApuRel (" + Chr(13)
        SQL = SQL + " Registro     ," + Chr(13)
        SQL = SQL + " Empresa      ," + Chr(13)
        SQL = SQL + " PisBase      ," + Chr(13)
        SQL = SQL + " PisImposto   ," + Chr(13)
        SQL = SQL + " CofinsBase   ," + Chr(13)
        SQL = SQL + " CofinsImposto," + Chr(13)
        SQL = SQL + " Tributado    ," + Chr(13)
        SQL = SQL + " Isento       ," + Chr(13)
        SQL = SQL + " St           ," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " VrIcms       ," + Chr(13)
        SQL = SQL + " Ipi          ," + Chr(13)
        SQL = SQL + " IcmsSt       ," + Chr(13)
        SQL = SQL + " Outras       ," + Chr(13)
        SQL = SQL + " RegLancto    ," + Chr(13)
        SQL = SQL + " Cfop         ," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Data         ," + Chr(13)
        SQL = SQL + " Tipo         )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " R.Registro," + Chr(13)
        SQL = SQL + " R.Empresa," + Chr(13)
        SQL = SQL + " I.PisBase ," + Chr(13)
        SQL = SQL + " I.PisImposto ," + Chr(13)
        SQL = SQL + " I.CofinsBase ," + Chr(13)
        SQL = SQL + " I.CofinsImposto ," + Chr(13)
        SQL = SQL + " I.Tributado ," + Chr(13)
        SQL = SQL + " I.Isento ," + Chr(13)
        SQL = SQL + " I.Outras ," + Chr(13)
        SQL = SQL + " I.St ," + Chr(13)
        SQL = SQL + " I.ValorContabil ," + Chr(13)
        SQL = SQL + " I.VrIcms ," + Chr(13)
        SQL = SQL + " I.Ipi ," + Chr(13)
        SQL = SQL + " I.IcmsSt ," + Chr(13)
        SQL = SQL + " V.Registro," + Chr(13)
        SQL = SQL + " V.Cfop," + Chr(13)
        SQL = SQL + " V.TipoMovimento," + Chr(13)
        SQL = SQL + " R.Data," + Chr(13)
        SQL = SQL + " 'GEMS'" + Chr(13)
        SQL = SQL + " FROM LivPisCofins R," + Chr(13)
        If OptIcms(0).Value = True Then
            SQL = SQL + "      LivPisCofinsGems I," + Chr(13)
        Else
            SQL = SQL + "      LivPisCofinsGemsIcms I," + Chr(13)
        End If
        SQL = SQL + "      EstGems V" + Chr(13)
        SQL = SQL + " WHERE R.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Registro = I.Gems" + Chr(13)
        SQL = SQL + " AND   R.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "R.Empresa") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If ChkTipo(1).Value = 1 Then
        SQL = " INSERT INTO LivPisCofinsApuRel (" + Chr(13)
        SQL = SQL + " Registro     ," + Chr(13)
        SQL = SQL + " Empresa      ," + Chr(13)
        SQL = SQL + " PisBase      ," + Chr(13)
        SQL = SQL + " PisImposto   ," + Chr(13)
        SQL = SQL + " CofinsBase   ," + Chr(13)
        SQL = SQL + " CofinsImposto," + Chr(13)
        SQL = SQL + " Tributado    ," + Chr(13)
        SQL = SQL + " Isento       ," + Chr(13)
        SQL = SQL + " St           ," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " VrIcms       ," + Chr(13)
        SQL = SQL + " Ipi          ," + Chr(13)
        SQL = SQL + " IcmsSt       ," + Chr(13)
        SQL = SQL + " Outras       ," + Chr(13)
        SQL = SQL + " RegLancto    ," + Chr(13)
        SQL = SQL + " Cfop         ," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Data         ," + Chr(13)
        SQL = SQL + " Tipo         )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " R.Registro," + Chr(13)
        SQL = SQL + " R.Empresa," + Chr(13)
        SQL = SQL + " I.PisBase ," + Chr(13)
        SQL = SQL + " I.PisImposto ," + Chr(13)
        SQL = SQL + " I.CofinsBase ," + Chr(13)
        SQL = SQL + " I.CofinsImposto ," + Chr(13)
        SQL = SQL + " I.Tributado ," + Chr(13)
        SQL = SQL + " I.Isento ," + Chr(13)
        SQL = SQL + " I.Outras ," + Chr(13)
        SQL = SQL + " I.St ," + Chr(13)
        SQL = SQL + " I.ValorContabil ," + Chr(13)
        SQL = SQL + " I.VrIcms ," + Chr(13)
        SQL = SQL + " I.Ipi ," + Chr(13)
        SQL = SQL + " I.IcmsSt ," + Chr(13)
        SQL = SQL + " V.Registro," + Chr(13)
        SQL = SQL + " V.Cfop," + Chr(13)
        SQL = SQL + " V.TipoMovimento," + Chr(13)
        SQL = SQL + " R.Data," + Chr(13)
        SQL = SQL + " 'DEV.DE CLIENTES'" + Chr(13)
        SQL = SQL + " FROM LivPisCofins R," + Chr(13)
        If OptIcms(0).Value = True Then
            SQL = SQL + "     LivPisCofinsPedidoDvCli I," + Chr(13)
        Else
            SQL = SQL + "     LivPisCofinsPedidoDvCliIcms I," + Chr(13)
        End If
        SQL = SQL + "     Estgems V" + Chr(13)
        SQL = SQL + " WHERE R.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Registro = I.Pedido" + Chr(13)
        SQL = SQL + " AND   R.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "R.Empresa") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If ChkTipo(2).Value = 1 Then
        SQL = " INSERT INTO LivPisCofinsApuRel (" + Chr(13)
        SQL = SQL + " Registro     ," + Chr(13)
        SQL = SQL + " Empresa      ," + Chr(13)
        SQL = SQL + " PisBase      ," + Chr(13)
        SQL = SQL + " PisImposto   ," + Chr(13)
        SQL = SQL + " CofinsBase   ," + Chr(13)
        SQL = SQL + " CofinsImposto," + Chr(13)
        SQL = SQL + " Tributado    ," + Chr(13)
        SQL = SQL + " Isento       ," + Chr(13)
        SQL = SQL + " St           ," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " VrIcms       ," + Chr(13)
        SQL = SQL + " Ipi          ," + Chr(13)
        SQL = SQL + " IcmsSt       ," + Chr(13)
        SQL = SQL + " Outras       ," + Chr(13)
        SQL = SQL + " RegLancto    ," + Chr(13)
        SQL = SQL + " Cfop         ," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Data         ," + Chr(13)
        SQL = SQL + " Tipo         )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " R.Registro," + Chr(13)
        SQL = SQL + " R.Empresa," + Chr(13)
        SQL = SQL + " I.PisBase * -1," + Chr(13)
        SQL = SQL + " I.PisImposto * -1," + Chr(13)
        SQL = SQL + " I.CofinsBase * -1," + Chr(13)
        SQL = SQL + " I.CofinsImposto * -1," + Chr(13)
        SQL = SQL + " I.Tributado * -1," + Chr(13)
        SQL = SQL + " I.Isento * -1," + Chr(13)
        SQL = SQL + " I.Outras * -1," + Chr(13)
        SQL = SQL + " I.St * -1," + Chr(13)
        SQL = SQL + " I.ValorContabil * -1," + Chr(13)
        SQL = SQL + " I.VrIcms * -1," + Chr(13)
        SQL = SQL + " I.Ipi * -1," + Chr(13)
        SQL = SQL + " I.IcmsSt * -1," + Chr(13)
        SQL = SQL + " V.Registro," + Chr(13)
        SQL = SQL + " V.Cfop," + Chr(13)
        SQL = SQL + " V.TipoMovimento," + Chr(13)
        SQL = SQL + " R.Data," + Chr(13)
        SQL = SQL + " 'FATURAMENTO'" + Chr(13)
        SQL = SQL + " FROM LivPisCofins R," + Chr(13)
        If OptIcms(0).Value = True Then
            SQL = SQL + "     LivPisCofinsPedido I," + Chr(13)
        Else
            SQL = SQL + "     LivPisCofinsPedidoIcms I," + Chr(13)
        End If
        SQL = SQL + "     VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE R.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Registro = I.Pedido" + Chr(13)
        SQL = SQL + " AND   R.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "R.Empresa") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If ChkTipo(3).Value = 1 Then
        SQL = " INSERT INTO LivPisCofinsApuRel (" + Chr(13)
        SQL = SQL + " Registro     ," + Chr(13)
        SQL = SQL + " Empresa      ," + Chr(13)
        SQL = SQL + " PisBase      ," + Chr(13)
        SQL = SQL + " PisImposto   ," + Chr(13)
        SQL = SQL + " CofinsBase   ," + Chr(13)
        SQL = SQL + " CofinsImposto," + Chr(13)
        SQL = SQL + " Tributado    ," + Chr(13)
        SQL = SQL + " Isento       ," + Chr(13)
        SQL = SQL + " St           ," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " VrIcms       ," + Chr(13)
        SQL = SQL + " Ipi          ," + Chr(13)
        SQL = SQL + " IcmsSt       ," + Chr(13)
        SQL = SQL + " Outras       ," + Chr(13)
        SQL = SQL + " RegLancto    ," + Chr(13)
        SQL = SQL + " Cfop         ," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Data         ," + Chr(13)
        SQL = SQL + " Tipo         )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " R.Registro," + Chr(13)
        SQL = SQL + " R.Empresa," + Chr(13)
        SQL = SQL + " I.PisBase * -1," + Chr(13)
        SQL = SQL + " I.PisImposto * -1," + Chr(13)
        SQL = SQL + " I.CofinsBase * -1," + Chr(13)
        SQL = SQL + " I.CofinsImposto * -1," + Chr(13)
        SQL = SQL + " I.Tributado * -1," + Chr(13)
        SQL = SQL + " I.Isento * -1," + Chr(13)
        SQL = SQL + " I.Outras * -1," + Chr(13)
        SQL = SQL + " I.St * -1," + Chr(13)
        SQL = SQL + " I.ValorContabil * -1," + Chr(13)
        SQL = SQL + " I.VrIcms * -1," + Chr(13)
        SQL = SQL + " I.Ipi * -1," + Chr(13)
        SQL = SQL + " I.IcmsSt * -1," + Chr(13)
        SQL = SQL + " V.Registro," + Chr(13)
        SQL = SQL + " V.Cfop," + Chr(13)
        SQL = SQL + " V.TipoMovimento," + Chr(13)
        SQL = SQL + " R.Data," + Chr(13)
        SQL = SQL + " 'DEV.A FORNECEDORES'" + Chr(13)
        SQL = SQL + " FROM LivPisCofins R," + Chr(13)
        If OptIcms(0).Value = True Then
            SQL = SQL + "     LivPisCofinsPedidoDv I," + Chr(13)
        Else
            SQL = SQL + "     LivPisCofinsPedidoDvIcms I," + Chr(13)
        End If
        SQL = SQL + "     VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE R.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Registro = I.Pedido" + Chr(13)
        SQL = SQL + " AND   R.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "R.Empresa") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If ChkTipo(4).Value = 1 Then
        SQL = " INSERT INTO LivPisCofinsApuRel (" + Chr(13)
        SQL = SQL + " Registro     ," + Chr(13)
        SQL = SQL + " Empresa      ," + Chr(13)
        SQL = SQL + " PisBase      ," + Chr(13)
        SQL = SQL + " PisImposto   ," + Chr(13)
        SQL = SQL + " CofinsBase   ," + Chr(13)
        SQL = SQL + " CofinsImposto," + Chr(13)
        SQL = SQL + " Tributado    ," + Chr(13)
        SQL = SQL + " Isento       ," + Chr(13)
        SQL = SQL + " St           ," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " VrIcms       ," + Chr(13)
        SQL = SQL + " Ipi          ," + Chr(13)
        SQL = SQL + " IcmsSt       ," + Chr(13)
        SQL = SQL + " Outras       ," + Chr(13)
        SQL = SQL + " RegLancto    ," + Chr(13)
        SQL = SQL + " Cfop         ," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Data         ," + Chr(13)
        SQL = SQL + " Tipo         )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " R.Registro," + Chr(13)
        SQL = SQL + " R.Empresa," + Chr(13)
        SQL = SQL + " I.PisBase * -1," + Chr(13)
        SQL = SQL + " I.PisImposto * -1," + Chr(13)
        SQL = SQL + " I.CofinsBase * -1," + Chr(13)
        SQL = SQL + " I.CofinsImposto * -1," + Chr(13)
        SQL = SQL + " I.Tributado * -1," + Chr(13)
        SQL = SQL + " I.Isento * -1," + Chr(13)
        SQL = SQL + " I.Outras * -1," + Chr(13)
        SQL = SQL + " I.St * -1," + Chr(13)
        SQL = SQL + " I.ValorContabil * -1," + Chr(13)
        SQL = SQL + " I.VrIcms * -1," + Chr(13)
        SQL = SQL + " I.Ipi * -1," + Chr(13)
        SQL = SQL + " I.IcmsSt * -1," + Chr(13)
        SQL = SQL + " V.Registro," + Chr(13)
        SQL = SQL + " V.Cfop," + Chr(13)
        SQL = SQL + " V.TipoMovimento," + Chr(13)
        SQL = SQL + " R.Data," + Chr(13)
        SQL = SQL + " 'FATURAMENTO BASE ECF'" + Chr(13)
        SQL = SQL + " FROM LivPisCofins R," + Chr(13)
        If OptIcms(0).Value = True Then
            SQL = SQL + "     LivPisCofinsEcf I," + Chr(13)
        Else
            SQL = SQL + "     LivPisCofinsEcfIcms I," + Chr(13)
        End If
        SQL = SQL + "     VendaPedido V" + Chr(13)
        SQL = SQL + " WHERE R.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Registro = I.Ecf" + Chr(13)
        SQL = SQL + " AND   R.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "R.Empresa") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
301
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivConfPisCofins.rpt") Then
        '*************************************************************************************************************************
        Sql_LivConfPisCofins
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivConfPisCofinsProd.rpt") Then
        '*************************************************************************************************************************
        Sql_LivConfPisCofinsProd
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivConfPisCofinsSint.rpt") Then
        '*************************************************************************************************************************
        Sql_LivConfPisCofinsSint
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub Sql_LivConfPisCofins()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Tipo," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Documento," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Data," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorTotal," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.BasePis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.BaseCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorIcms," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.TipoMovimento," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Nome," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ChaveNfe," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Referencia," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Nome," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Cfop," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Quantidade," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Unitario," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Total," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.PisBase," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.CofinsBase," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.AliquotaPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.AliquotaCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Pis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Cofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.ValorIcms," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.CstPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.CstCofins" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivConfPisCofinsCapaRel LivConfPisCofinsCapaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivConfPisCofinsItemRel LivConfPisCofinsItemRel" + Chr(13)
    SQL = SQL + " WHERE WorkEmpObs.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Codigo = LivConfPisCofinsCapaRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND   LivConfPisCofinsCapaRel.Registro = LivConfPisCofinsItemRel.Registro" + Chr(13)
    SQL = SQL + " AND   LivConfPisCofinsCapaRel.Documento = LivConfPisCofinsItemRel.NumNota" + Chr(13)
End Sub
'*********************************************************************************************************************************
Private Sub Sql_LivConfPisCofinsProd()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Tipo," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Documento," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Data," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorTotal," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.BasePis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.BaseCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ValorIcms," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.TipoMovimento," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Nome," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.ChaveNfe," + Chr(13)
    SQL = SQL + "     Cep.Nome," + Chr(13)
    SQL = SQL + "     Cep.Uf," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Referencia," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Nome," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Cfop," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Quantidade," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Unitario," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Total," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.PisBase," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.CofinsBase," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.AliquotaPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.AliquotaCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Pis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.Cofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.ValorIcms," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.CstPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsItemRel.CstCofins" + Chr(13)
    SQL = SQL + " FROM    " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "         " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivConfPisCofinsCapaRel LivConfPisCofinsCapaRel," + Chr(13)
    SQL = SQL + "         " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivConfPisCofinsItemRel LivConfPisCofinsItemRel," + Chr(13)
    SQL = SQL + "         " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "         " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE WorkEmpObs.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Codigo = LivConfPisCofinsCapaRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND   LivConfPisCofinsCapaRel.Registro = LivConfPisCofinsItemRel.Registro" + Chr(13)
    SQL = SQL + " AND   LivConfPisCofinsCapaRel.Documento = LivConfPisCofinsItemRel.NumNota" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivConfPisCofinsCapaRel.Tipo ASC" + Chr(13)
End Sub
'*********************************************************************************************************************************
Private Sub Sql_LivConfPisCofinsSint()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.Tipo," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.CstPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.CstCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.AliquotaPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.AliquotaCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.PisBase," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.ValorPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.CofinsBase," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.ValorCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSInRel.VrIcms," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSINTotRel.Empresa," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSINTotRel.CredBasePis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSINTotRel.deBBasePis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSINTotRel.TotBasePis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSINTotRel.TotValorPis," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSINTotRel.TotBaseCofins," + Chr(13)
    SQL = SQL + "     LivConfPisCofinsSINTotRel.TotValorCofins" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivConfPisCofinsSInRel LivConfPisCofinsSInRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivConfPisCofinsSINTotRel LivConfPisCofinsSINTotRel" + Chr(13)
    SQL = SQL + " WHERE WorkEmpObs.Empresa = LivConfPisCofinsSInRel.Empresa" + Chr(13)
    SQL = SQL + " AND   WorkEmpObs.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   WorkEmpObs.Empresa = LivConfPisCofinsSINTotRel.Empresa" + Chr(13)
End Sub
'*********************************************************************************************************************************
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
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
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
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
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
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
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub TxtUltPagina_GotFocus()
    TxtUltPagina.SelStart = 0
    TxtUltPagina.SelLength = Len(TxtUltPagina)
End Sub
Private Sub TxtUltPagina_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltPagina_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtUltPagina_LostFocus()
    '*****************************************************************************************************************************
    SQL = "UPDATE  " + "T" + UsuarioCodigo + "_LivPagina  SET Pagina = " + MSqlStr(CStr(TxtUltPagina - 1))
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Public Sub ProcessaTmpPisCofins(ByVal DataInicio As Date, ByVal DataFim As Date, ByVal Empresa As String, ByVal EmpresaEntrada As String, ByVal Entradas As Integer, ByVal DevCliente As Integer, ByVal Faturamento As Integer, ByVal Ecf As Integer)
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp AS" + Chr(13)
    SQL = SQL + " SELECT G.Registro" + Chr(13)
    SQL = SQL + "        ,F.Nome AS Tipo " + Chr(13)
    SQL = SQL + "        ,G.Documento" + Chr(13)
    SQL = SQL + "        ,G.Empresa" + Chr(13)
    SQL = SQL + "        ,G.Cfop" + Chr(13)
    SQL = SQL + "        ,G.Data" + Chr(13)
    SQL = SQL + "        ,NVL(G.SituacaoDocFiscal, '00') AS Situacao" + Chr(13)
    SQL = SQL + "        ,G.Valortotal" + Chr(13)
    SQL = SQL + "        ,G.ValorContabil" + Chr(13)
    SQL = SQL + "        ,G.Basepis" + Chr(13)
    SQL = SQL + "        ,G.Basecofins" + Chr(13)
    SQL = SQL + "        ,G.Valorpis" + Chr(13)
    SQL = SQL + "        ,G.Valorcofins" + Chr(13)
    SQL = SQL + "        ,G.Icms AS ValorIcms" + Chr(13)
    SQL = SQL + "        ,G.Tipomovimento" + Chr(13)
    SQL = SQL + "        ,G.DocumentoEmitente" + Chr(13)
    SQL = SQL + "        ,F.Nome" + Chr(13)
    SQL = SQL + "        ,G.ChaveNfe" + Chr(13)
    SQL = SQL + "   FROM  EstGems          G" + Chr(13)
    SQL = SQL + "        ,CadTipoMovimento T" + Chr(13)
    SQL = SQL + "        ,CadFornecedor    F" + Chr(13)
    SQL = SQL + "  WHERE 1 = 2" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp AS" + Chr(13)
    SQL = SQL + " SELECT I.Registro" + Chr(13)
    SQL = SQL + "        ,P.Referencia" + Chr(13)
    SQL = SQL + "        ,P.Nome" + Chr(13)
    SQL = SQL + "        ,I.Cfop" + Chr(13)
    SQL = SQL + "        ,I.Quantidade" + Chr(13)
    SQL = SQL + "        ,I.Unitario" + Chr(13)
    SQL = SQL + "        ,I.Total" + Chr(13)
    SQL = SQL + "        ,I.PisBase" + Chr(13)
    SQL = SQL + "        ,I.CofinsBase" + Chr(13)
    SQL = SQL + "        ,I.AliquotaPis" + Chr(13)
    SQL = SQL + "        ,I.AliquotaCofins" + Chr(13)
    SQL = SQL + "        ,I.Pis" + Chr(13)
    SQL = SQL + "        ,I.Cofins" + Chr(13)
    SQL = SQL + "        ,I.ValorIcms" + Chr(13)
    SQL = SQL + "        ,I.CstPis" + Chr(13)
    SQL = SQL + "        ,I.CstCofins" + Chr(13)
    SQL = SQL + "        ,G.Documento AS NumNota" + Chr(13)
    SQL = SQL + "    FROM Estgems          G" + Chr(13)
    SQL = SQL + "        ,EstgemsItem      I" + Chr(13)
    SQL = SQL + "        ,CadProduto       P" + Chr(13)
    SQL = SQL + "  WHERE 1 = 2" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If Entradas = 1 Then
        '*************************************************************************************************************************
       'ENTRADAS DIVERSAS
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp" + Chr(13)
        SQL = SQL + " SELECT  DISTINCT G.Registro," + Chr(13)
        SQL = SQL + "         'Entradas Diversas'," + Chr(13)
        SQL = SQL + "         G.Documento," + Chr(13)
        SQL = SQL + "         G.Empresa," + Chr(13)
        SQL = SQL + "         G.Cfop," + Chr(13)
        SQL = SQL + "         G.Data," + Chr(13)
        SQL = SQL + "         NVL(G.SituacaoDocFiscal,'00')," + Chr(13)
        SQL = SQL + "         G.Valortotal," + Chr(13)
        SQL = SQL + "         G.ValorContabil," + Chr(13)
        SQL = SQL + "         G.Basepis," + Chr(13)
        SQL = SQL + "         G.Basecofins," + Chr(13)
        SQL = SQL + "         G.Valorpis," + Chr(13)
        SQL = SQL + "         G.Valorcofins," + Chr(13)
        SQL = SQL + "         G.Icms AS ValorIcms," + Chr(13)
        SQL = SQL + "         G.Tipomovimento," + Chr(13)
        SQL = SQL + "         G.DocumentoEmitente," + Chr(13)
        SQL = SQL + "         F.Nome," + Chr(13)
        SQL = SQL + "         G.ChaveNfe" + Chr(13)
        SQL = SQL + "   FROM  EstGems          G," + Chr(13)
        SQL = SQL + "         EstgemsItem      I," + Chr(13)
        SQL = SQL + "         CadTipoMovimento T," + Chr(13)
        SQL = SQL + "         CobDocTipo       C," + Chr(13)
        SQL = SQL + "         CadFornecedor    F" + Chr(13)
        SQL = SQL + "  WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "    AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "    AND G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "    AND G.EmpresaEntrada IN " + EmpresaEntrada + Chr(13)
        SQL = SQL + "    AND G.DocumentoEspecie = C.Codigo" + Chr(13)
        SQL = SQL + "    AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "    AND G.SituacaoDocFiscal NOT IN ('02', '04')" + Chr(13)
        SQL = SQL + "    AND SUBSTR(I.Cfop,2) NOT IN ('202', '411')" + Chr(13)
        SQL = SQL + "    AND G.Cfop < '5000'" + Chr(13)
        SQL = SQL + "    AND G.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "    AND T.Codigo = G.TipoMovimento" + Chr(13)
        SQL = SQL + "    AND G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "    AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "    AND T.Telecomunicacao IS NULL" + Chr(13)
        If CDate(TxtDatMin) >= "01/01/2020" Then
           SQL = SQL + " AND SUBSTR(G.Cfop,2,3) NOT IN ('253')" + Chr(13)
           SQL = SQL + " AND C.ModeloFiscal NOT IN ('06', '28', '29', '66')" + Chr(13)
        Else
           SQL = SQL + " AND T.EnergiaEletrica IS NULL " + Chr(13)
        End If
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ITENS DAS ENTRADAS DIVERSAS
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp" + Chr(13)
        SQL = SQL + " SELECT  I.Registro," + Chr(13)
        SQL = SQL + "         P.Referencia," + Chr(13)
        SQL = SQL + "         P.Nome," + Chr(13)
        SQL = SQL + "         I.Cfop," + Chr(13)
        SQL = SQL + "         I.Quantidade," + Chr(13)
        SQL = SQL + "         I.Unitario," + Chr(13)
        SQL = SQL + "         I.Total," + Chr(13)
        SQL = SQL + "         I.PisBase," + Chr(13)
        SQL = SQL + "         I.CofinsBase," + Chr(13)
        SQL = SQL + "         I.AliquotaPis," + Chr(13)
        SQL = SQL + "         I.AliquotaCofins," + Chr(13)
        SQL = SQL + "         I.Pis," + Chr(13)
        SQL = SQL + "         I.Cofins," + Chr(13)
        SQL = SQL + "         I.ValorIcms," + Chr(13)
        SQL = SQL + "         I.CstPis," + Chr(13)
        SQL = SQL + "         I.CstCofins," + Chr(13)
        SQL = SQL + "         G.Documento" + Chr(13)
        SQL = SQL + "   FROM  Estgems          G," + Chr(13)
        SQL = SQL + "         EstgemsItem      I," + Chr(13)
        SQL = SQL + "         CadTipoMovimento T," + Chr(13)
        SQL = SQL + "         CadProduto       P," + Chr(13)
        SQL = SQL + "         LivCfop          L" + Chr(13)
        SQL = SQL + "  WHERE G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "    AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Cfop = L.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Quantidade * I.Embalagem > 0" + Chr(13)
        SQL = SQL + "    AND I.Registro IN" + Chr(13)
        SQL = SQL + "        (SELECT DISTINCT G.Registro" + Chr(13)
        SQL = SQL + "           FROM EstGems          G," + Chr(13)
        SQL = SQL + "                EstgemsItem      I," + Chr(13)
        SQL = SQL + "                CadTipoMovimento T," + Chr(13)
        SQL = SQL + "                CobDocTipo       C," + Chr(13)
        SQL = SQL + "                CadFornecedor    F" + Chr(13)
        SQL = SQL + "          WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "            AND G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "            AND G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "            AND G.EmpresaEntrada IN " + EmpresaEntrada + Chr(13)
        SQL = SQL + "            AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "            AND G.DocumentoEspecie = C.Codigo" + Chr(13)
        SQL = SQL + "            AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "            AND G.SituacaoDocFiscal NOT IN ('02', '04')" + Chr(13)
        SQL = SQL + "            AND SUBSTR(I.Cfop,2) NOT IN ('202', '411')" + Chr(13)
        SQL = SQL + "            AND G.Cfop < '5000'" + Chr(13)
        SQL = SQL + "            AND G.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "            AND T.Codigo = G.TipoMovimento" + Chr(13)
        SQL = SQL + "            AND G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "            AND T.Transporte IS NULL" + Chr(13)
        If CDate(TxtDatMin) >= "01/01/2020" Then
           SQL = SQL + "         AND SUBSTR(G.Cfop,2,3) NOT IN ('253')" + Chr(13)
           SQL = SQL + "         AND C.ModeloFiscal NOT IN ('06', '28', '29', '66')" + Chr(13)
        Else
           SQL = SQL + "         AND T.EnergiaEletrica IS NULL " + Chr(13)
        End If
        SQL = SQL + "            AND T.Telecomunicacao IS NULL)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ENTRADAS SERVICO
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + "       G.Registro," + Chr(13)
        SQL = SQL + "       'Entradas - Servico'," + Chr(13)
        SQL = SQL + "       G.Documento," + Chr(13)
        SQL = SQL + "       G.Empresa," + Chr(13)
        SQL = SQL + "       G.Cfop," + Chr(13)
        SQL = SQL + "       G.Data," + Chr(13)
        SQL = SQL + "       NVL(G.SituacaoDocFiscal,'00') AS Situacao," + Chr(13)
        SQL = SQL + "       G.ValorTotal," + Chr(13)
        SQL = SQL + "       G.ValorContabil," + Chr(13)
        SQL = SQL + "       NVL(G.BasePis,0) AS BasePis," + Chr(13)
        SQL = SQL + "       NVL(G.BaseCofins,0) AS BaseCofins," + Chr(13)
        SQL = SQL + "       NVL(G.ValorPis,0) AS ValorPis," + Chr(13)
        SQL = SQL + "       NVL(G.ValorCofins,0) AS ValorCofins," + Chr(13)
        SQL = SQL + "       NVL(G.Icms,0) AS ValorIcms," + Chr(13)
        SQL = SQL + "       G.TipoMovimento," + Chr(13)
        SQL = SQL + "       G.Documentoemitente," + Chr(13)
        SQL = SQL + "       F.Nome," + Chr(13)
        SQL = SQL + "       G.ChaveNfe" + Chr(13)
        SQL = SQL + " FROM EstGems G, EstgemsServ S, CadTipoMovimento T, CadFornecedor F" + Chr(13)
        SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + " AND   G.Registro = S.Registro" + Chr(13)
        SQL = SQL + " AND   T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + " AND   G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + " AND   G.EmpresaEntrada IN " + EmpresaEntrada + Chr(13)
        SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   G.DocumentoEspecie <> 'CT'" + Chr(13)
        SQL = SQL + " AND   T.EnergiaEletrica IS NULL" + Chr(13)
        SQL = SQL + " AND   T.Transporte IS NULL" + Chr(13)
        SQL = SQL + " AND   T.Telecomunicacao IS NULL" + Chr(13)
        SQL = SQL + " AND   T.Codigo = G.Tipomovimento" + Chr(13)
        SQL = SQL + " AND   G.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NOT NULL)" + Chr(13)
        SQL = SQL + " ORDER BY G.Documentodata,G.Registro" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ITENS DAS ENTRADAS SERVIÇO
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp" + Chr(13)
        SQL = SQL + " SELECT I.Registro," + Chr(13)
        SQL = SQL + "        P.Referencia," + Chr(13)
        SQL = SQL + "        P.Nome," + Chr(13)
        SQL = SQL + "        I.Cfop," + Chr(13)
        SQL = SQL + "        I.Quantidade," + Chr(13)
        SQL = SQL + "        I.Unitario," + Chr(13)
        SQL = SQL + "        I.Total," + Chr(13)
        SQL = SQL + "        I.PisBase," + Chr(13)
        SQL = SQL + "        I.CofinsBase," + Chr(13)
        SQL = SQL + "        I.AliquotaPis," + Chr(13)
        SQL = SQL + "        I.AliquotaCofins," + Chr(13)
        SQL = SQL + "        I.Pis," + Chr(13)
        SQL = SQL + "        I.Cofins," + Chr(13)
        SQL = SQL + "        I.ValorIcms," + Chr(13)
        SQL = SQL + "        I.CstPis," + Chr(13)
        SQL = SQL + "        I.CstCofins," + Chr(13)
        SQL = SQL + "        G.Documento" + Chr(13)
        SQL = SQL + " FROM  EstGems     G," + Chr(13)
        SQL = SQL + "       EstGemsItem I," + Chr(13)
        SQL = SQL + "       CadProduto  P," + Chr(13)
        SQL = SQL + "       LivCfop L" + Chr(13)
        SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13) + Chr(13)
        SQL = SQL + "   AND G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "   AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "   AND I.Cfop = L.Codigo" + Chr(13)
        SQL = SQL + "   AND G.Registro IN" + Chr(13)
        SQL = SQL + "     (SELECT G.Registro" + Chr(13)
        SQL = SQL + "        FROM EstGems          G" + Chr(13)
        SQL = SQL + "            ,EstgemsServ      S" + Chr(13)
        SQL = SQL + "            ,CadTipoMovimento T" + Chr(13)
        SQL = SQL + "            ,CadFornecedor    F" + Chr(13)
        SQL = SQL + "       WHERE G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "         AND G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "         AND G.Registro = S.Registro" + Chr(13)
        SQL = SQL + "         AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "         AND G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "         AND G.EmpresaEntrada IN " + EmpresaEntrada + Chr(13)
        SQL = SQL + "         AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "         AND G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + "         AND G.DocumentoEspecie <> 'CT'" + Chr(13)
        SQL = SQL + "         AND T.EnergiaEletrica IS NULL" + Chr(13)
        SQL = SQL + "         AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "         AND T.Telecomunicacao IS NULL" + Chr(13)
        SQL = SQL + "         AND T.Codigo = G.Tipomovimento" + Chr(13)
        SQL = SQL + "         AND G.Cfop IN" + Chr(13)
        SQL = SQL + "               (SELECT Codigo FROM LivCfop WHERE Servico IS NOT NULL))" + Chr(13)
        SQL = SQL + "    ORDER BY G.DocumentoData," + Chr(13)
        SQL = SQL + "             G.Registro," + Chr(13)
        SQL = SQL + "             I.Sequencia" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ENTRADAS ENERGIA
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp" + Chr(13)
        SQL = SQL + " SELECT G.Registro," + Chr(13)
        SQL = SQL + "        'Entradas - Energia Elétrica'," + Chr(13)
        SQL = SQL + "        G.Documento," + Chr(13)
        SQL = SQL + "        G.Empresa," + Chr(13)
        SQL = SQL + "        G.Cfop," + Chr(13)
        SQL = SQL + "        G.Data," + Chr(13)
        SQL = SQL + "        G.SituacaoDocFiscal," + Chr(13)
        SQL = SQL + "        G.ValorTotal," + Chr(13)
        SQL = SQL + "        G.ValorContabil," + Chr(13)
        SQL = SQL + "        G.ValorContabil AS BasePis," + Chr(13)
        SQL = SQL + "        G.ValorContabil AS BaseCofins," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.Pis) FROM EstGemsItem I WHERE I.Registro = G.Registro) AS ValorPis," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.Cofins) FROM EstGemsItem I WHERE I.Registro = G.Registro) AS ValorCofins," + Chr(13)
        SQL = SQL + "        G.Icms AS ValorIcms," + Chr(13)
        SQL = SQL + "        G.TipoMovimento," + Chr(13)
        SQL = SQL + "        G.DocumentoEmitente," + Chr(13)
        SQL = SQL + "        C.Nome," + Chr(13)
        SQL = SQL + "        G.ChaveNfe" + Chr(13)
        SQL = SQL + "   FROM  EstGems          G" + Chr(13)
        SQL = SQL + "        ,CadFornecedor    C" + Chr(13)
        SQL = SQL + "        ,CadTipoMovimento T" + Chr(13)
        SQL = SQL + "        ,CobDocTipo       CD" + Chr(13)
        SQL = SQL + "        ,LivCfop          L" + Chr(13)
        SQL = SQL + "  WHERE G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "    AND G.DocumentoEmitente = C.Codigo" + Chr(13)
        SQL = SQL + "    AND G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "    AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "    AND G.Cfop = L.Codigo" + Chr(13)
        SQL = SQL + "    AND G.DocumentoEspecie = CD.Codigo" + Chr(13)
        If CDate(TxtDatMin) >= "01/01/2020" Then
            SQL = SQL + "AND ((CD.ModeloFiscal IN ('06', '28', '29'))" + Chr(13)
            SQL = SQL + " OR (SUBSTR(G.Cfop,2,3) IN ('253') AND CD.ModeloFiscal in ('55', '66') AND G.ChaveNfe IS NOT NULL))" + Chr(13)
        Else
            SQL = SQL + "AND T.EnergiaEletrica = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + " ORDER BY G.Data," + Chr(13)
        SQL = SQL + "          G.Registro" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ITENS DAS ENTRADAS ENERGIA
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp" + Chr(13)
        SQL = SQL + " SELECT I.Registro," + Chr(13)
        SQL = SQL + "        P.Referencia," + Chr(13)
        SQL = SQL + "        P.Nome," + Chr(13)
        SQL = SQL + "        I.Cfop," + Chr(13)
        SQL = SQL + "        I.Quantidade," + Chr(13)
        SQL = SQL + "        I.Unitario," + Chr(13)
        SQL = SQL + "        I.Total," + Chr(13)
        SQL = SQL + "        I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "        I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "        (SELECT MAX(I2.AliquotaPis) FROM EstGemsItem I2 WHERE I2.Registro = G.Registro AND I2.Produto = I.Produto) AS AliquotaPis," + Chr(13)
        SQL = SQL + "        (SELECT MAX(I2.AliquotaCofins) FROM EstGemsItem I2 WHERE I2.Registro = G.Registro AND I2.Produto = I.Produto) AS AliquotaCofins," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I2.Pis) FROM EstGemsItem I2 WHERE I2.Registro = G.Registro AND I2.Produto = I.Produto) AS ValorPis," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I2.Cofins) FROM EstGemsItem I2 WHERE I2.Registro = G.Registro AND I2.Produto = I.Produto) AS ValorCofins," + Chr(13)
        SQL = SQL + "        I.ValorIcms AS ValorIcms," + Chr(13)
        SQL = SQL + "        T.CstPis," + Chr(13)
        SQL = SQL + "        T.CstCofins," + Chr(13)
        SQL = SQL + "        G.Documento" + Chr(13)
        SQL = SQL + "   FROM EstGems          G," + Chr(13)
        SQL = SQL + "        Estgemsitem      I," + Chr(13)
        SQL = SQL + "        Cadproduto       P," + Chr(13)
        SQL = SQL + "        CadFornecedor    F," + Chr(13)
        SQL = SQL + "        CobDocTipo       C," + Chr(13)
        SQL = SQL + "        CadTipoMovimento T" + Chr(13)
        SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "   AND G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "   AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "   AND G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "   AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "   AND G.DocumentoEspecie = C.Codigo" + Chr(13)
        SQL = SQL + "   AND G.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND T.IncidentePisCofins = 'X'" + Chr(13)
        If CDate(TxtDatMin) >= "01/01/2020" Then
            SQL = SQL + "AND ((C.ModeloFiscal IN ('06', '28', '29'))" + Chr(13)
            SQL = SQL + " OR (SUBSTR(I.Cfop,2,3) IN ('253') AND C.ModeloFiscal in ('55', '66') AND G.ChaveNfe IS NOT NULL))" + Chr(13)
        Else
            SQL = SQL + "AND T.EnergiaEletrica = " + MSqlStr("X") + Chr(13)
        End If
        SQL = SQL + " ORDER BY I.Registro" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ENTRADAS TRANSPORTES
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp" + Chr(13)
        SQL = SQL + " SELECT  G.Registro," + Chr(13)
        SQL = SQL + "         'Entradas - Transporte'," + Chr(13)
        SQL = SQL + "         G.Documento," + Chr(13)
        SQL = SQL + "         G.Empresa," + Chr(13)
        SQL = SQL + "         G.Cfop," + Chr(13)
        SQL = SQL + "         G.Data," + Chr(13)
        SQL = SQL + "         G.SituacaoDocFiscal," + Chr(13)
        SQL = SQL + "         G.ValorTotal," + Chr(13)
        SQL = SQL + "         G.ValorContabil," + Chr(13)
        SQL = SQL + "         G.ValorContabil AS BasePis," + Chr(13)
        SQL = SQL + "         G.ValorContabil AS BaseCofins," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.Pis) FROM EstGemsItem I WHERE I.Registro = G.Registro) AS ValorPis," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.Cofins) FROM EstGemsItem I WHERE I.Registro = G.Registro) AS ValorCofins," + Chr(13)
        SQL = SQL + "         G.Icms AS ValorIcms," + Chr(13)
        SQL = SQL + "         G.TipoMovimento," + Chr(13)
        SQL = SQL + "         G.DocumentoEmitente," + Chr(13)
        SQL = SQL + "         F.Nome," + Chr(13)
        SQL = SQL + "         G.ChaveNfe" + Chr(13)
        SQL = SQL + "    FROM EstGems          G," + Chr(13)
        SQL = SQL + "         CadFornecedor    F," + Chr(13)
        SQL = SQL + "         CadTipoMovimento T" + Chr(13)
        SQL = SQL + "   WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "   AND   G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND   T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "   AND   T.Transporte = 'X'" + Chr(13)
        SQL = SQL + "   AND   G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "   AND   G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "   AND   G.DocumentoEspecie = 'CT'" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ITENS DAS ENTRADAS TRANSPORTES
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp" + Chr(13)
        SQL = SQL + " SELECT I.Registro," + Chr(13)
        SQL = SQL + "        C.Referencia," + Chr(13)
        SQL = SQL + "        C.Nome," + Chr(13)
        SQL = SQL + "        I.Cfop," + Chr(13)
        SQL = SQL + "        I.Quantidade," + Chr(13)
        SQL = SQL + "        I.Unitario," + Chr(13)
        SQL = SQL + "        I.Total," + Chr(13)
        SQL = SQL + "        I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "        I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "        T.CreditoPisPer AS AliquotaPis," + Chr(13)
        SQL = SQL + "        T.CreditoCofinsPer AS AliquotaCofins," + Chr(13)
        SQL = SQL + "        I.Pis AS Pis," + Chr(13)
        SQL = SQL + "        I.Cofins AS Cofins," + Chr(13)
        SQL = SQL + "        I.ValorIcms AS ValorIcms," + Chr(13)
        SQL = SQL + "        T.CstPis AS CstPis," + Chr(13)
        SQL = SQL + "        T.CstCofins AS CstCofins," + Chr(13)
        SQL = SQL + "        G.Documento" + Chr(13)
        SQL = SQL + "   FROM EstGems          G," + Chr(13)
        SQL = SQL + "        CadProduto       C," + Chr(13)
        SQL = SQL + "        Estgemsitem      I," + Chr(13)
        SQL = SQL + "        CadTipoMovimento T" + Chr(13)
        SQL = SQL + "  WHERE G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Registro = G.Registro" + Chr(13)
        SQL = SQL + "    And I.Produto = C.Codigo" + Chr(13)
        SQL = SQL + "    AND G.Registro IN (SELECT G.Registro" + Chr(13)
        SQL = SQL + "                         FROM EstGems          G," + Chr(13)
        SQL = SQL + "                              CadFornecedor    F," + Chr(13)
        SQL = SQL + "                              CadTipoMovimento T" + Chr(13)
        SQL = SQL + "                        WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "                          AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "                          AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "                          AND T.Transporte = 'X'" + Chr(13)
        SQL = SQL + "                          AND G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "                          AND G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "                          AND G.DocumentoEspecie = 'CT')" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ENTRADAS TELECOMUNICAÇÃO
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp" + Chr(13)
        SQL = SQL + " SELECT G.Registro," + Chr(13)
        SQL = SQL + "        'Entradas - Telecomunicação'," + Chr(13)
        SQL = SQL + "        G.Documento," + Chr(13)
        SQL = SQL + "        G.Empresa," + Chr(13)
        SQL = SQL + "        G.Cfop," + Chr(13)
        SQL = SQL + "        G.Data," + Chr(13)
        SQL = SQL + "        G.SituacaoDocFiscal," + Chr(13)
        SQL = SQL + "        G.ValorTotal," + Chr(13)
        SQL = SQL + "        G.ValorContabil," + Chr(13)
        SQL = SQL + "        G.ValorContabil AS BasePis," + Chr(13)
        SQL = SQL + "        G.ValorContabil AS BaseCofins," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.Pis) FROM EstGemsItem I WHERE I.Registro = G.Registro) AS ValorPis," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.Cofins) FROM EstGemsItem I WHERE I.Registro = G.Registro) AS ValorCofins," + Chr(13)
        SQL = SQL + "        G.Icms AS ValorIcms," + Chr(13)
        SQL = SQL + "        G.TipoMovimento," + Chr(13)
        SQL = SQL + "        G.DocumentoEmitente," + Chr(13)
        SQL = SQL + "        F.Nome," + Chr(13)
        SQL = SQL + "        G.ChaveNfe" + Chr(13)
        SQL = SQL + "   FROM EstGems          G," + Chr(13)
        SQL = SQL + "        CadFornecedor    F," + Chr(13)
        SQL = SQL + "        CadTipoMovimento T" + Chr(13)
        SQL = SQL + "  WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "  AND   T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "  AND   G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "  AND   T.Telecomunicacao = 'X'" + Chr(13)
        SQL = SQL + "  AND   G.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "  AND   G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "  AND   G.Empresa IN " + Empresa + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ITENS DAS ENTRADAS TELECOMUNICAÇÃO
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp" + Chr(13)
        SQL = SQL + " SELECT I.Registro," + Chr(13)
        SQL = SQL + "        P.Referencia," + Chr(13)
        SQL = SQL + "        P.Nome," + Chr(13)
        SQL = SQL + "        I.Cfop," + Chr(13)
        SQL = SQL + "        I.Quantidade," + Chr(13)
        SQL = SQL + "        I.Unitario," + Chr(13)
        SQL = SQL + "        I.Total," + Chr(13)
        SQL = SQL + "        I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "        I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "        T.CreditoPisPer AS AliquotaPis," + Chr(13)
        SQL = SQL + "        T.CreditoCofinsPer AS AliquotaCofins," + Chr(13)
        SQL = SQL + "        I.Pis AS ValorPis," + Chr(13)
        SQL = SQL + "        I.Cofins AS ValorCofins," + Chr(13)
        SQL = SQL + "        I.ValorIcms AS ValorIcms," + Chr(13)
        SQL = SQL + "        T.CstPis AS CstPis," + Chr(13)
        SQL = SQL + "        T.CstCofins AS CstCofins," + Chr(13)
        SQL = SQL + "        G.Documento" + Chr(13)
        SQL = SQL + "   FROM EstGems          G," + Chr(13)
        SQL = SQL + "        EstGemsItem      I," + Chr(13)
        SQL = SQL + "        CadProduto       P," + Chr(13)
        SQL = SQL + "        CadTipoMovimento T" + Chr(13)
        SQL = SQL + "  WHERE G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND G.Registro IN (SELECT G.Registro" + Chr(13)
        SQL = SQL + "                         FROM EstGems          G," + Chr(13)
        SQL = SQL + "                              CadFornecedor    F," + Chr(13)
        SQL = SQL + "                              CadTipoMovimento T" + Chr(13)
        SQL = SQL + "                        WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "                          AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "                          AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "                          AND T.Telecomunicacao = 'X'" + Chr(13)
        SQL = SQL + "                          AND G.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "                          AND G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "                          AND G.Empresa IN " + Empresa + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If DevCliente = 1 Then
        '*************************************************************************************************************************
       'DEV CLIENTES
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp" + Chr(13)
        SQL = SQL + " SELECT  DISTINCT G.Registro," + Chr(13)
        SQL = SQL + "         'Dev Cliente'," + Chr(13)
        SQL = SQL + "         G.Documento," + Chr(13)
        SQL = SQL + "         G.Empresa," + Chr(13)
        SQL = SQL + "         G.Cfop," + Chr(13)
        SQL = SQL + "         G.Data," + Chr(13)
        SQL = SQL + "         NVL(G.SituacaoDocFiscal,'00')," + Chr(13)
        SQL = SQL + "         G.Valortotal," + Chr(13)
        SQL = SQL + "         G.ValorContabil," + Chr(13)
        SQL = SQL + "         G.Basepis," + Chr(13)
        SQL = SQL + "         G.Basecofins," + Chr(13)
        SQL = SQL + "         G.Valorpis," + Chr(13)
        SQL = SQL + "         G.Valorcofins," + Chr(13)
        SQL = SQL + "         G.Icms AS ValorIcms," + Chr(13)
        SQL = SQL + "         G.Tipomovimento," + Chr(13)
        SQL = SQL + "         G.DocumentoEmitente," + Chr(13)
        SQL = SQL + "         F.Nome," + Chr(13)
        SQL = SQL + "         G.ChaveNfe" + Chr(13)
        SQL = SQL + "   FROM  EstGems          G," + Chr(13)
        SQL = SQL + "         EstGemsItem      I," + Chr(13)
        SQL = SQL + "         CadTipoMovimento T," + Chr(13)
        SQL = SQL + "         CadFornecedor    F" + Chr(13)
        SQL = SQL + "  WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "    AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "    AND G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "    AND G.EmpresaEntrada IN " + EmpresaEntrada + Chr(13)
        SQL = SQL + "    AND SUBSTR(I.Cfop,2) IN ('202', '411')" + Chr(13)
        SQL = SQL + "    AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "    AND G.SituacaoDocFiscal NOT IN ('02', '04')" + Chr(13)
        SQL = SQL + "    AND G.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "    AND T.Codigo = G.TipoMovimento" + Chr(13)
        SQL = SQL + "    AND G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "    AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "    AND T.Telecomunicacao IS NULL" + Chr(13)
        SQL = SQL + "    AND T.EnergiaEletrica IS NULL " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ITENS DEV CLIENTES
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp" + Chr(13)
        SQL = SQL + " SELECT  I.Registro," + Chr(13)
        SQL = SQL + "         P.Referencia," + Chr(13)
        SQL = SQL + "         P.Nome," + Chr(13)
        SQL = SQL + "         I.Cfop," + Chr(13)
        SQL = SQL + "         I.Quantidade," + Chr(13)
        SQL = SQL + "         I.Unitario," + Chr(13)
        SQL = SQL + "         I.Total," + Chr(13)
        SQL = SQL + "         I.PisBase," + Chr(13)
        SQL = SQL + "         I.CofinsBase," + Chr(13)
        SQL = SQL + "         I.AliquotaPis," + Chr(13)
        SQL = SQL + "         I.AliquotaCofins," + Chr(13)
        SQL = SQL + "         I.Pis," + Chr(13)
        SQL = SQL + "         I.Cofins," + Chr(13)
        SQL = SQL + "         I.ValorIcms," + Chr(13)
        SQL = SQL + "         I.CstPis," + Chr(13)
        SQL = SQL + "         I.CstCofins," + Chr(13)
        SQL = SQL + "         G.Documento" + Chr(13)
        SQL = SQL + "   FROM  Estgems          G," + Chr(13)
        SQL = SQL + "         EstgemsItem      I," + Chr(13)
        SQL = SQL + "         CadTipoMovimento T," + Chr(13)
        SQL = SQL + "         CadProduto       P," + Chr(13)
        SQL = SQL + "         LivCfop          L" + Chr(13)
        SQL = SQL + "  WHERE G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "    AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Cfop = L.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Quantidade * I.Embalagem > 0" + Chr(13)
        SQL = SQL + "    AND I.Registro IN" + Chr(13)
        SQL = SQL + "        (SELECT DISTINCT G.Registro" + Chr(13)
        SQL = SQL + "           FROM EstGems          G," + Chr(13)
        SQL = SQL + "                EstGemsItem      I," + Chr(13)
        SQL = SQL + "                CadTipoMovimento T," + Chr(13)
        SQL = SQL + "                CadFornecedor    F" + Chr(13)
        SQL = SQL + "          WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "            AND G.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "            AND G.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "            AND G.EmpresaEntrada IN " + EmpresaEntrada + Chr(13)
        SQL = SQL + "            AND SUBSTR(I.Cfop,2) IN ('202', '411')" + Chr(13)
        SQL = SQL + "            AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "            AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "            AND G.SituacaoDocFiscal NOT IN ('02', '04')" + Chr(13)
        SQL = SQL + "            AND G.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "            AND T.Codigo = G.TipoMovimento" + Chr(13)
        SQL = SQL + "            AND G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + "            AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "            AND T.EnergiaEletrica IS NULL " + Chr(13)
        SQL = SQL + "            AND T.Telecomunicacao IS NULL)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If Faturamento = 1 Then
        '*************************************************************************************************************************
       'FATURAMENTO
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp" + Chr(13)
        SQL = SQL + " SELECT V.Registro," + Chr(13)
        SQL = SQL + "        'Faturamento'," + Chr(13)
        SQL = SQL + "        V.Nota," + Chr(13)
        SQL = SQL + "        V.Empresa," + Chr(13)
        SQL = SQL + "        V.Cfop," + Chr(13)
        SQL = SQL + "        V.DataPedido," + Chr(13)
        SQL = SQL + "        NVL(V.SituacaoDocFiscal,'00')," + Chr(13)
        SQL = SQL + "        V.ValorTotal," + Chr(13)
        SQL = SQL + "        V.ValorContabil," + Chr(13)
        SQL = SQL + "        V.BasePis," + Chr(13)
        SQL = SQL + "        V.BaseCofins," + Chr(13)
        SQL = SQL + "        V.ValorPis," + Chr(13)
        SQL = SQL + "        V.ValorCofins," + Chr(13)
        SQL = SQL + "        V.Icms AS ValorIcms," + Chr(13)
        SQL = SQL + "        V.TipoMovimento," + Chr(13)
        SQL = SQL + "        V.Destinatario," + Chr(13)
        SQL = SQL + "        C.Nome," + Chr(13)
        SQL = SQL + "        V.ChaveNfe" + Chr(13)
        SQL = SQL + "   FROM VendaPedido      V" + Chr(13)
        SQL = SQL + "       ,CadTipoMovimento T" + Chr(13)
        SQL = SQL + "       ,CadDestinatario  C" + Chr(13)
        SQL = SQL + "  WHERE V.DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "    AND V.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "    AND V.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND V.Destinatario = C.Codigo" + Chr(13)
        SQL = SQL + "    AND V.Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
        SQL = SQL + "    AND V.SituacaoDocFiscal NOT IN ('02', '04')" + Chr(13)
        SQL = SQL + "    AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "    AND V.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "    AND V.TipoMovimento IN" + Chr(13)
        SQL = SQL + "           (SELECT Codigo FROM CadTipomovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "    AND V.Cfop > '5000'" + Chr(13)
        SQL = SQL + "    AND V.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ITENS DO FATURAMENTO
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp" + Chr(13)
        SQL = SQL + " SELECT I.Registro," + Chr(13)
        SQL = SQL + "        P.Referencia," + Chr(13)
        SQL = SQL + "        P.Nome," + Chr(13)
        SQL = SQL + "        I.Cfop," + Chr(13)
        SQL = SQL + "        I.Quantidade," + Chr(13)
        SQL = SQL + "        I.Unitario," + Chr(13)
        SQL = SQL + "        I.Total," + Chr(13)
        SQL = SQL + "        I.PisBase," + Chr(13)
        SQL = SQL + "        I.CofinsBase," + Chr(13)
        SQL = SQL + "        I.Aliquotapis," + Chr(13)
        SQL = SQL + "        I.Aliquotacofins," + Chr(13)
        SQL = SQL + "        I.Pis," + Chr(13)
        SQL = SQL + "        I.Cofins," + Chr(13)
        SQL = SQL + "        I.ValorIcms AS ValorIcms," + Chr(13)
        SQL = SQL + "        I.Cstpis," + Chr(13)
        SQL = SQL + "        I.CstCofins," + Chr(13)
        SQL = SQL + "        V.Nota" + Chr(13)
        SQL = SQL + "   FROM  VendaPedido     V," + Chr(13)
        SQL = SQL + "         VendapedidoItem I," + Chr(13)
        SQL = SQL + "         Cadproduto      P," + Chr(13)
        SQL = SQL + "         Livcfop         L" + Chr(13)
        SQL = SQL + "  WHERE V.DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "    AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "    AND I.Quantidade >= 0" + Chr(13)
        SQL = SQL + "    AND V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND P.Codigo = I.Produto" + Chr(13)
        SQL = SQL + "    AND I.Cfop = L.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NULL)" + Chr(13)
        SQL = SQL + "    AND SUBSTR(I.Cfop,2) NOT IN ('201', '202', '411', '929')" + Chr(13)
        SQL = SQL + "    AND V.Registro IN" + Chr(13)
        SQL = SQL + "           (SELECT V.Registro" + Chr(13)
        SQL = SQL + "              FROM VendaPedido      V," + Chr(13)
        SQL = SQL + "                   CadTipoMovimento T," + Chr(13)
        SQL = SQL + "                   CadDestinatario  C" + Chr(13)
        SQL = SQL + "             WHERE V.DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "               AND V.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "               AND V.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "               AND V.Destinatario = C.Codigo" + Chr(13)
        SQL = SQL + "               AND V.Registro IN (SELECT Registro FROM VendaPedidoItem)" + Chr(13)
        SQL = SQL + "               AND V.SituacaoDocFiscal NOT IN ('02', '04')" + Chr(13)
        SQL = SQL + "               AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "               AND V.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "               AND V.TipoMovimento IN" + Chr(13)
        SQL = SQL + "                      (SELECT Codigo" + Chr(13)
        SQL = SQL + "                         FROM CadTipomovimento" + Chr(13)
        SQL = SQL + "                        WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "               AND V.Cfop > '5000'" + Chr(13)
        SQL = SQL + "               AND V.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NULL))" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'FATURAMENTO SERVICO
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp" + Chr(13)
        SQL = SQL + " SELECT V.Registro," + Chr(13)
        SQL = SQL + "       'Faturamento - Servico'," + Chr(13)
        SQL = SQL + "       V.Nota," + Chr(13)
        SQL = SQL + "       V.Empresa," + Chr(13)
        SQL = SQL + "       V.Cfop," + Chr(13)
        SQL = SQL + "       V.DataPedido," + Chr(13)
        SQL = SQL + "       NVL(V.SituacaoDocFiscal, '00') AS Situacao," + Chr(13)
        SQL = SQL + "       V.Valortotal," + Chr(13)
        SQL = SQL + "       V.ValorContabil," + Chr(13)
        SQL = SQL + "       NVL(V.BasePis,0) AS BasePis," + Chr(13)
        SQL = SQL + "       NVL(V.Basecofins,0) AS BaseCofins," + Chr(13)
        SQL = SQL + "       NVL(ValorPis, 0) AS ValorPis," + Chr(13)
        SQL = SQL + "       NVL(ValorCofins, 0) AS ValorCofins," + Chr(13)
        SQL = SQL + "       V.Icms AS ValorIcms," + Chr(13)
        SQL = SQL + "       V.TipoMovimento," + Chr(13)
        SQL = SQL + "       V.Destinatario," + Chr(13)
        SQL = SQL + "       C.Nome," + Chr(13)
        SQL = SQL + "       V.ChaveNfe" + Chr(13)
        SQL = SQL + "  FROM VendaPedido     V," + Chr(13)
        SQL = SQL + "       CadDestinatario C" + Chr(13)
        SQL = SQL + " WHERE V.DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "   AND C.Codigo = V.Destinatario" + Chr(13)
        SQL = SQL + "   AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "   AND V.TipoMovimento IN" + Chr(13)
        SQL = SQL + "      (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "   AND V.Registro IN (SELECT Registro FROM VendaPedidoServ)" + Chr(13)
        SQL = SQL + "   AND V.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "   AND V.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "   AND V.Cfop IN (SELECT Codigo FROM LivCfop WHERE Servico IS NOT NULL)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ITENS DO FATURAMENTO SERVICO
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp" + Chr(13)
        SQL = SQL + " SELECT V.Registro AS Registro," + Chr(13)
        SQL = SQL + "        P.Referencia," + Chr(13)
        SQL = SQL + "        P.Nome," + Chr(13)
        SQL = SQL + "        T.Cfop," + Chr(13)
        SQL = SQL + "        T.Quantidade," + Chr(13)
        SQL = SQL + "        T.Unitario," + Chr(13)
        SQL = SQL + "        T.Total," + Chr(13)
        SQL = SQL + "        I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + "        I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + "        CASE WHEN TRUNC (" + Chr(13)
        SQL = SQL + "                          CASE WHEN I.PisBase = 0" + Chr(13)
        SQL = SQL + "                               THEN 0" + Chr(13)
        SQL = SQL + "                               ELSE ROUND (I.Pis/I.PisBase*100,2)" + Chr(13)
        SQL = SQL + "                          END" + Chr(13)
        SQL = SQL + "                         ) = 1" + Chr(13)
        SQL = SQL + "             THEN 1.65" + Chr(13)
        SQL = SQL + "             ELSE 0" + Chr(13)
        SQL = SQL + "        END AS CreditoPisPer," + Chr(13)
        SQL = SQL + "        CASE WHEN TRUNC (" + Chr(13)
        SQL = SQL + "                          CASE WHEN I.CofinsBase = 0" + Chr(13)
        SQL = SQL + "                               THEN 0" + Chr(13)
        SQL = SQL + "                               ELSE ROUND (I.Cofins/I.CofinsBase*100,2)" + Chr(13)
        SQL = SQL + "                          END" + Chr(13)
        SQL = SQL + "                        ) = 7" + Chr(13)
        SQL = SQL + "             THEN 7.6" + Chr(13)
        SQL = SQL + "             ELSE 0" + Chr(13)
        SQL = SQL + "        END AS CreditoCofinsPer," + Chr(13)
        SQL = SQL + "        I.Pis AS ValorPis," + Chr(13)
        SQL = SQL + "        I.Cofins AS ValorCofins," + Chr(13)
        SQL = SQL + "        0 AS ValorIcms," + Chr(13)
        SQL = SQL + "        '01' AS CstPis," + Chr(13)
        SQL = SQL + "        '01' AS CstCofins," + Chr(13)
        SQL = SQL + "        V.Nota" + Chr(13)
        SQL = SQL + "   FROM VendaPedido     V," + Chr(13)
        SQL = SQL + "        VendaPedidoServ I," + Chr(13)
        SQL = SQL + "        VendaPedidoItem T," + Chr(13)
        SQL = SQL + "        CadProduto      P," + Chr(13)
        SQL = SQL + "        LivCfop         L" + Chr(13)
        SQL = SQL + "  WHERE V.DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "    AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "    AND I.Registro = T.Registro" + Chr(13)
        SQL = SQL + "    And T.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND V.TipoMovimento IN" + Chr(13)
        SQL = SQL + "           (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "    AND V.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "    AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "    AND V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND V.Cfop = L.Codigo" + Chr(13)
        SQL = SQL + "    AND V.Registro IN" + Chr(13)
        SQL = SQL + "         (SELECT  V.Registro" + Chr(13)
        SQL = SQL + "             FROM VendaPedido     V," + Chr(13)
        SQL = SQL + "                  CadDestinatario C" + Chr(13)
        SQL = SQL + "            WHERE V.DataPedido BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "              AND C.Codigo = V.Destinatario" + Chr(13)
        SQL = SQL + "              AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "              AND V.TipoMovimento IN" + Chr(13)
        SQL = SQL + "                      (SELECT Codigo" + Chr(13)
        SQL = SQL + "                         FROM CadTipoMovimento" + Chr(13)
        SQL = SQL + "                        WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "              AND V.Registro IN (SELECT Registro FROM VendaPedidoServ)" + Chr(13)
        SQL = SQL + "              AND V.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "              AND V.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + "              AND V.Cfop IN" + Chr(13)
        SQL = SQL + "                     (SELECT Codigo FROM LivCfop WHERE Servico IS NOT NULL))" + Chr(13)
        SQL = SQL + "  ORDER BY V.DataPedido," + Chr(13)
        SQL = SQL + "           V.Registro," + Chr(13)
        SQL = SQL + "           I.Produto" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If Ecf = 1 Then
        '*************************************************************************************************************************
       'FATURAMENTO - ECF
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsCapaTmp" + Chr(13)
        SQL = SQL + " SELECT V.Registro," + Chr(13)
        SQL = SQL + "        'Faturamento - Ecf'," + Chr(13)
        SQL = SQL + "        V.Ecf," + Chr(13)
        SQL = SQL + "        V.Empresa," + Chr(13)
        SQL = SQL + "        V.Cfop," + Chr(13)
        SQL = SQL + "        V.Data," + Chr(13)
        SQL = SQL + "        '00'," + Chr(13)
        SQL = SQL + "        V.ValorTotal," + Chr(13)
        SQL = SQL + "        V.ValorContabil," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.PisBase)    FROM VendaEcfCupomItem I,VendaEcfCupom E WHERE V.Registro = I.Registro AND I.Registro = E.Registro  AND I.Cupom = E.Cupom AND E.Situacao = '00') AS BasePis," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.CofinsBase) FROM VendaEcfCupomItem I,VendaEcfCupom E WHERE V.Registro = I.Registro AND I.Registro = E.Registro  AND I.Cupom = E.Cupom AND E.Situacao = '00') AS BaseCofins," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.Pis)        FROM VendaEcfCupomItem I,VendaEcfCupom E WHERE V.Registro = I.Registro AND I.Registro = E.Registro  AND I.Cupom = E.Cupom AND E.Situacao = '00') AS ValorPis," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.Cofins)     FROM VendaEcfCupomItem I,VendaEcfCupom E WHERE V.Registro = I.Registro AND I.Registro = E.Registro  AND I.Cupom = E.Cupom AND E.Situacao = '00') AS ValorCofins," + Chr(13)
        SQL = SQL + "        (SELECT SUM(I.ValorIcms)  FROM VendaEcfCupomItem I,VendaEcfCupom E WHERE V.Registro = I.Registro AND I.Registro = E.Registro  AND I.Cupom = E.Cupom AND E.Situacao = '00') AS ValorIcms," + Chr(13)
        SQL = SQL + "        V.TipoMovimento," + Chr(13)
        SQL = SQL + "        '00000-0'," + Chr(13)
        SQL = SQL + "        'Cliente final'," + Chr(13)
        SQL = SQL + "        ' '" + Chr(13)
        SQL = SQL + "    FROM VendaEcf    V" + Chr(13)
        SQL = SQL + "   WHERE V.Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "     AND V.Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "     AND V.Ecf IN (SELECT ECF FROM LivEcf WHERE Empresa IN " + Empresa + " )" + Chr(13)
        SQL = SQL + "     AND V.GerencialOk IS NULL" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'ITENS DO FATURAMENTO - ECF
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsItemTmp" + Chr(13)
        SQL = SQL + " SELECT I.Registro," + Chr(13)
        SQL = SQL + "        P.Referencia," + Chr(13)
        SQL = SQL + "        P.Nome," + Chr(13)
        SQL = SQL + "        I.Cfop," + Chr(13)
        SQL = SQL + "        SUM(I.Quantidade) AS Quantidade," + Chr(13)
        SQL = SQL + "        ROUND((SUM(I.Total) / SUM(I.Quantidade)),2) AS Unitario," + Chr(13)
        SQL = SQL + "        SUM(I.Total) AS Total," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase) AS PisBase," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase) AS CofinsBase," + Chr(13)
        SQL = SQL + "        I.AliquotaPis," + Chr(13)
        SQL = SQL + "        I.AliquotaCofins," + Chr(13)
        SQL = SQL + "        SUM(I.Pis) AS Pis," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins) AS Cofins," + Chr(13)
        SQL = SQL + "        I.ValorIcms," + Chr(13)
        SQL = SQL + "        I.CstPis," + Chr(13)
        SQL = SQL + "        I.CstCofins," + Chr(13)
        SQL = SQL + "        V.Ecf" + Chr(13)
        SQL = SQL + "   FROM VendaEcfCupomItem I," + Chr(13)
        SQL = SQL + "        VendaEcf          V," + Chr(13)
        SQL = SQL + "        VendaEcfCupom     E," + Chr(13)
        SQL = SQL + "        CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE I.Total > 0" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND E.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND E.Cupom = I.Cupom" + Chr(13)
        SQL = SQL + "    AND I.Registro IN (SELECT V.Registro" + Chr(13)
        SQL = SQL + "                         FROM VendaEcf V" + Chr(13)
        SQL = SQL + "                        WHERE Empresa IN " + Empresa + Chr(13)
        SQL = SQL + "                          AND V.Ecf IN (SELECT ECF FROM LivEcf WHERE Empresa IN " + Empresa + " )" + Chr(13)
        SQL = SQL + "                          AND Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataFim) + Chr(13)
        SQL = SQL + "                          AND GerencialOk IS NULL)" + Chr(13)
        SQL = SQL + "    AND E.Situacao = " + MSqlStr("00") + Chr(13)
        SQL = SQL + " GROUP BY I.Registro," + Chr(13)
        SQL = SQL + "          P.Referencia," + Chr(13)
        SQL = SQL + "          P.Nome," + Chr(13)
        SQL = SQL + "          I.Cfop," + Chr(13)
        SQL = SQL + "          I.AliquotaPis," + Chr(13)
        SQL = SQL + "          I.AliquotaCofins," + Chr(13)
        SQL = SQL + "          I.CstPis," + Chr(13)
        SQL = SQL + "          I.CstCofins," + Chr(13)
        SQL = SQL + "          I.ValorIcms," + Chr(13)
        SQL = SQL + "          V.Ecf" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Public Sub ProcessaTmpPisCofinsSint()
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTotTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp(" + Chr(13)
    SQL = SQL + " Empresa           VARCHAR2(02)," + Chr(13)
    SQL = SQL + " Tipo              VARCHAR2(30)," + Chr(13)
    SQL = SQL + " CstPis            VARCHAR2(2)," + Chr(13)
    SQL = SQL + " CstCofins         VARCHAR2(2)," + Chr(13)
    SQL = SQL + " AliquotaPis       NUMBER(8,4)," + Chr(13)
    SQL = SQL + " AliquotaCofins    NUMBER(8,4)," + Chr(13)
    SQL = SQL + " PisBase           NUMBER," + Chr(13)
    SQL = SQL + " ValorPis          NUMBER," + Chr(13)
    SQL = SQL + " CofinsBase        NUMBER," + Chr(13)
    SQL = SQL + " ValorCofins       NUMBER," + Chr(13)
    SQL = SQL + " VrIcms            NUMBER)" + Chr(13)
    SQL = SQL + " TABLESPACE Dados" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTotTmp(" + Chr(13)
    SQL = SQL + " Empresa           VARCHAR2(02)," + Chr(13)
    SQL = SQL + " CredBasePis       NUMBER," + Chr(13)
    SQL = SQL + " CredValorPis      NUMBER," + Chr(13)
    SQL = SQL + " CredBaseCofins    NUMBER," + Chr(13)
    SQL = SQL + " CredValorCofins   NUMBER," + Chr(13)
    SQL = SQL + " DebBasePis        NUMBER," + Chr(13)
    SQL = SQL + " DebValorPis       NUMBER," + Chr(13)
    SQL = SQL + " DebBaseCofins     NUMBER," + Chr(13)
    SQL = SQL + " DebValorCofins    NUMBER," + Chr(13)
    SQL = SQL + " TotBasePis        NUMBER," + Chr(13)
    SQL = SQL + " TotValorPis       NUMBER," + Chr(13)
    SQL = SQL + " TotBaseCofins     NUMBER," + Chr(13)
    SQL = SQL + " TotValorCofins    NUMBER," + Chr(13)
    SQL = SQL + " VrIcms            NUMBER)" + Chr(13)
    SQL = SQL + " TABLESPACE Dados" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    If ChkTipo(0).Value = 1 Then
        '*************************************************************************************************************************
       'Compras
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
        If Consolidado = True Then
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + " SELECT G.Empresa," + Chr(13)
        End If
        SQL = SQL + "        'COMPRAS'," + Chr(13)
        SQL = SQL + "        NVL(I.Cstpis,'*') AS CstPis," + Chr(13)
        SQL = SQL + "        I.CstCofins," + Chr(13)
        SQL = SQL + "        I.AliquotaPis," + Chr(13)
        SQL = SQL + "        I.AliquotaCofins," + Chr(13)
        SQL = SQL + "        SUM(I.Pisbase)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)" + Chr(13)
        SQL = SQL + "   FROM Estgems          G," + Chr(13)
        SQL = SQL + "        EstgemsItem      I," + Chr(13)
        SQL = SQL + "        CadtipoMovimento T," + Chr(13)
        SQL = SQL + "        CadProduto       P" + Chr(13)
        SQL = SQL + "  WHERE G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
        SQL = SQL + "    AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "    AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "    AND T.Energiaeletrica IS NULL" + Chr(13)
        SQL = SQL + "    AND T.Telecomunicacao IS NULL" + Chr(13)
        SQL = SQL + "    AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "    AND SUBSTR(I.Cfop,2) NOT IN ('202', '411')" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "    GROUP BY I.AliquotaCofins," + Chr(13)
        SQL = SQL + "             I.CstPis," + Chr(13)
        If Consolidado = True Then
            SQL = SQL + "             " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + "             G.Empresa," + Chr(13)
        End If
        SQL = SQL + "             I.AliquotaPis," + Chr(13)
        SQL = SQL + "             I.CstCofins" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'Despesas
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
        If Consolidado = True Then
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + " SELECT G.Empresa," + Chr(13)
        End If
        SQL = SQL + "        'DESPESAS'," + Chr(13)
        SQL = SQL + "        I.Cstpis AS CstPis," + Chr(13)
        SQL = SQL + "        I.CstCofins AS CstCofins," + Chr(13)
        SQL = SQL + "        I.AliquotaPis AS AliquotaPis," + Chr(13)
        SQL = SQL + "        I.AliquotaCofins AS AliquotaCofins," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase) AS PisBase," + Chr(13)
        SQL = SQL + "        SUM(I.Pis) AS Pis," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase) AS CofinsBase," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins) AS Cofins," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)" + Chr(13)
        SQL = SQL + "   FROM Estgems          G," + Chr(13)
        SQL = SQL + "        EstgemsItem      I," + Chr(13)
        SQL = SQL + "        CadtipoMovimento T," + Chr(13)
        SQL = SQL + "        CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
        SQL = SQL + "    AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "    AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "    AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND (T.Energiaeletrica IS NOT NULL OR T.Telecomunicacao IS NOT NULL OR T.Transporte IS NOT NULL)" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + " GROUP BY I.CstCofins," + Chr(13)
        SQL = SQL + "          I.Cstpis," + Chr(13)
        If Consolidado = True Then
            SQL = SQL + "             " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + "          G.Empresa," + Chr(13)
        End If
        SQL = SQL + "          I.AliquotaPis," + Chr(13)
        SQL = SQL + "          I.AliquotaCofins" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If ChkTipo(1).Value = 1 Then
        '*************************************************************************************************************************
       'Devolução de cliente
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
        If Consolidado = True Then
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + " SELECT G.Empresa," + Chr(13)
        End If
        SQL = SQL + "        'DEVOLUÇÃO CLIENTE'," + Chr(13)
        SQL = SQL + "        NVL(I.Cstpis,'*') AS CstPis," + Chr(13)
        SQL = SQL + "        I.CstCofins," + Chr(13)
        SQL = SQL + "        I.AliquotaPis," + Chr(13)
        SQL = SQL + "        I.AliquotaCofins," + Chr(13)
        SQL = SQL + "        SUM(I.Pisbase)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)," + Chr(13)
        SQL = SQL + "        SUM (I.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)" + Chr(13)
        SQL = SQL + "   FROM Estgems     G," + Chr(13)
        SQL = SQL + "   EstgemsItem      I," + Chr(13)
        SQL = SQL + "   CadtipoMovimento T," + Chr(13)
        SQL = SQL + "   CadProduto       P" + Chr(13)
        SQL = SQL + " WHERE G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
        SQL = SQL + "   AND G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "   AND I.Produto = p.codigo" + Chr(13)
        SQL = SQL + "   AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + "   AND G.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "   AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "   AND T.Energiaeletrica IS NULL" + Chr(13)
        SQL = SQL + "   AND T.Telecomunicacao IS NULL" + Chr(13)
        SQL = SQL + "   AND G.DocumentoEspecie <> 'CT'" + Chr(13)
        SQL = SQL + "   AND T.Transporte IS NULL" + Chr(13)
        SQL = SQL + "   AND SUBSTR(I.Cfop,2) IN ('202','411')" + Chr(13)
        SQL = SQL + "   AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "   GROUP BY I.CstCofins," + Chr(13)
        SQL = SQL + "            I.CstPis," + Chr(13)
        If Consolidado = True Then
            SQL = SQL + "             " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + "            G.Empresa," + Chr(13)
        End If
        SQL = SQL + "            I.AliquotaPis," + Chr(13)
        SQL = SQL + "            I.AliquotaCofins" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If ChkTipo(2).Value = 1 Then
        '*************************************************************************************************************************
       'Faturamento
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
        If Consolidado = True Then
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + " SELECT V.Empresa," + Chr(13)
        End If
        SQL = SQL + "        'FATURAMENTO'," + Chr(13)
        SQL = SQL + "        NVL(I.CstPis,'*') AS CstPis," + Chr(13)
        SQL = SQL + "        I.CstCofins," + Chr(13)
        SQL = SQL + "        I.AliquotaPis," + Chr(13)
        SQL = SQL + "        I.AliquotaCofins," + Chr(13)
        SQL = SQL + "        SUM(I.Pisbase)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)," + Chr(13)
        SQL = SQL + "        SUM (i.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)" + Chr(13)
        SQL = SQL + "   FROM VendaPedido      V," + Chr(13)
        SQL = SQL + "        VendaPedidoItem  I," + Chr(13)
        SQL = SQL + "        CadTipoMovimento T," + Chr(13)
        SQL = SQL + "        CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
        SQL = SQL + "    AND V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND V.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "    AND SUBSTR(I.Cfop,2) NOT IN ('201', '202', '411', '929')" + Chr(13)
        SQL = SQL + "    AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + " GROUP BY I.CstCofins," + Chr(13)
        SQL = SQL + "          I.CstPis," + Chr(13)
        If Consolidado = True Then
            SQL = SQL + "             " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + "          V.Empresa," + Chr(13)
        End If
        SQL = SQL + "          I.AliquotaPis," + Chr(13)
        SQL = SQL + "          I.AliquotaCofins" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If ChkTipo(3).Value = 1 Then
        '*************************************************************************************************************************
       'Devolução Fornecedor
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
        If Consolidado = True Then
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + " SELECT V.Empresa," + Chr(13)
        End If
        SQL = SQL + "        'DEVOLUÇÃO FORNECEDOR'," + Chr(13)
        SQL = SQL + "        NVL(I.CstPis,'*') AS CstPis," + Chr(13)
        SQL = SQL + "        I.CstCofins," + Chr(13)
        SQL = SQL + "        I.AliquotaPis," + Chr(13)
        SQL = SQL + "        I.AliquotaCofins," + Chr(13)
        SQL = SQL + "        SUM(I.Pisbase)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)" + Chr(13)
        SQL = SQL + "   FROM VendaPedido       V," + Chr(13)
        SQL = SQL + "        VendaPedidoItem   I," + Chr(13)
        SQL = SQL + "        CadTipoMovimento  T," + Chr(13)
        SQL = SQL + "        CadProduto        P" + Chr(13)
        SQL = SQL + "  WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa")
        SQL = SQL + "    AND V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND V.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND T.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN ('5201','6201','7201','5202','6202','7202','5411','6411','7411')" + Chr(13)
        SQL = SQL + "    AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + " GROUP BY I.CstCofins," + Chr(13)
        SQL = SQL + "          I.CstPis," + Chr(13)
        If Consolidado = True Then
            SQL = SQL + "             " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + "          V.Empresa," + Chr(13)
        End If
        SQL = SQL + "          I.AliquotaPis," + Chr(13)
        SQL = SQL + "          I.AliquotaCofins" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If ChkTipo(4).Value = 1 Then
        '*************************************************************************************************************************
       'Faturamento ECF
        '*************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
        If Consolidado = True Then
            SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + " SELECT V.Empresa," + Chr(13)
        End If
        SQL = SQL + "        'FATURAMENTO ECF'," + Chr(13)
        SQL = SQL + "        NVL(I.CstPis,'*') AS CstPis," + Chr(13)
        SQL = SQL + "        NVL(I.CstCofins,'*') AS CstCofins," + Chr(13)
        SQL = SQL + "        I.AliquotaPis," + Chr(13)
        SQL = SQL + "        I.AliquotaCofins," + Chr(13)
        SQL = SQL + "        SUM(I.Pisbase) AS PisBase," + Chr(13)
        SQL = SQL + "        SUM(I.Pis) AS Pis," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase) AS CofinsBase," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins) AS Cofins," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)" + Chr(13)
        SQL = SQL + "   FROM VendaEcf          V," + Chr(13)
        SQL = SQL + "        VendaEcfCupomItem I," + Chr(13)
        SQL = SQL + "        VendaEcfCupom     E" + Chr(13)
        SQL = SQL + "  WHERE V.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa")
        SQL = SQL + "    AND V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "    AND V.Registro = E.Registro" + Chr(13)
        SQL = SQL + "    AND I.Cupom = E.Cupom" + Chr(13)
        SQL = SQL + "    AND E.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND I.Total > 0" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "    AND E.Situacao = " + MSqlStr("00") + Chr(13)
        SQL = SQL + " GROUP BY I.CstCofins," + Chr(13)
        SQL = SQL + "          I.CstPis," + Chr(13)
        If Consolidado = True Then
            SQL = SQL + "             " + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        Else
            SQL = SQL + "          V.Empresa," + Chr(13)
        End If
        SQL = SQL + "          I.AliquotaPis," + Chr(13)
        SQL = SQL + "          I.AliquotaCofins" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If Consolidado = True Then
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTotTmp" + Chr(13)
        SQL = SQL + " SELECT Empresa," + Chr(13)
        SQL = SQL + "        SUM(CredBasePis)," + Chr(13)
        SQL = SQL + "        SUM(CredValorPis)," + Chr(13)
        SQL = SQL + "        SUM(CredBAseCofins)," + Chr(13)
        SQL = SQL + "        SUM(CredValorCofins)," + Chr(13)
        SQL = SQL + "        SUM(DebBasePis)," + Chr(13)
        SQL = SQL + "        SUM(DebValorPis)," + Chr(13)
        SQL = SQL + "        SUM(DebBAseCofins)," + Chr(13)
        SQL = SQL + "        SUM(DebValorCofins)," + Chr(13)
        SQL = SQL + "        ABS(SUM(DebBasePis - CredBasePis)) AS TotBasePis," + Chr(13)
        SQL = SQL + "        ABS(SUM(DebValorPis - CredValorPis)) AS TotValorPis," + Chr(13)
        SQL = SQL + "        ABS(SUM(DebBaseCofins - CredBaseCofins)) AS TotBaseCofins," + Chr(13)
        SQL = SQL + "        ABS(SUM(DebValorCofins - CredValorCofins)) As TotValorCofins," + Chr(13)
        SQL = SQL + "        ABS(SUM(DebValorIcms - CredValorIcms)) As TotValorIcms" + Chr(13)
        SQL = SQL + "  FROM (SELECT Empresa," + Chr(13)
        SQL = SQL + "               SUM(PisBase) AS CredBasePis," + Chr(13)
        SQL = SQL + "               SUM(ValorPis) AS CredValorPis," + Chr(13)
        SQL = SQL + "               SUM(CofinsBase) AS CredBAseCofins," + Chr(13)
        SQL = SQL + "               SUM(ValorCofins) AS CredValorCofins," + Chr(13)
        SQL = SQL + "               0 AS DebBasePis," + Chr(13)
        SQL = SQL + "               0 AS DebValorPis," + Chr(13)
        SQL = SQL + "               0 AS DebBAseCofins," + Chr(13)
        SQL = SQL + "               0 AS DebValorCofins," + Chr(13)
        SQL = SQL + "               SUM(ValorIcms) AS CredValorIcms" + Chr(13)
        SQL = SQL + "          FROM " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
        SQL = SQL + "         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "           AND CstPis > '49'" + Chr(13)
        SQL = SQL + "      GROUP BY Empresa" + Chr(13)
        SQL = SQL + "      UNION" + Chr(13)
        SQL = SQL + "        SELECT Empresa," + Chr(13)
        SQL = SQL + "               0 AS CredBasePis," + Chr(13)
        SQL = SQL + "               0 AS CredValorPis," + Chr(13)
        SQL = SQL + "               0 AS CredBAseCofins," + Chr(13)
        SQL = SQL + "               0 AS CredValorCofins," + Chr(13)
        SQL = SQL + "               SUM(PisBase) AS DebBasePis," + Chr(13)
        SQL = SQL + "               SUM(ValorPis) AS DebValorPis," + Chr(13)
        SQL = SQL + "               SUM(CofinsBase) AS DebBaseCofins," + Chr(13)
        SQL = SQL + "               SUM(ValorCofins) As DebValorCofins," + Chr(13)
        SQL = SQL + "               SUM(ValorIcms) AS DebValorIcms" + Chr(13)
        SQL = SQL + "          From " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
        SQL = SQL + "         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "           AND CstPis < '50'" + Chr(13)
        SQL = SQL + "      GROUP BY Empresa) A" + Chr(13)
        SQL = SQL + "     GROUP BY Empresa" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        For A = 0 To ListaEmpresaSelecionado.ListCount - 1
            SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTotTmp" + Chr(13)
            SQL = SQL + " SELECT Empresa," + Chr(13)
            SQL = SQL + "        SUM(CredBasePis)," + Chr(13)
            SQL = SQL + "        SUM(CredValorPis)," + Chr(13)
            SQL = SQL + "        SUM(CredBAseCofins)," + Chr(13)
            SQL = SQL + "        SUM(CredValorCofins)," + Chr(13)
            SQL = SQL + "        SUM(DebBasePis)," + Chr(13)
            SQL = SQL + "        SUM(DebValorPis)," + Chr(13)
            SQL = SQL + "        SUM(DebBAseCofins)," + Chr(13)
            SQL = SQL + "        SUM(DebValorCofins)," + Chr(13)
            SQL = SQL + "        ABS(SUM(DebBasePis - CredBasePis)) AS TotBasePis," + Chr(13)
            SQL = SQL + "        ABS(SUM(DebValorPis - CredValorPis)) AS TotValorPis," + Chr(13)
            SQL = SQL + "        ABS(SUM(DebBaseCofins - CredBaseCofins)) AS TotBaseCofins," + Chr(13)
            SQL = SQL + "        ABS(SUM(DebValorCofins - CredValorCofins)) As TotValorCofins," + Chr(13)
            SQL = SQL + "        ABS(SUM(DebValorIcms - CredValorIcms)) As TotValorIcms" + Chr(13)
            SQL = SQL + "  FROM (SELECT Empresa," + Chr(13)
            SQL = SQL + "               SUM(PisBase) AS CredBasePis," + Chr(13)
            SQL = SQL + "               SUM(ValorPis) AS CredValorPis," + Chr(13)
            SQL = SQL + "               SUM(CofinsBase) AS CredBAseCofins," + Chr(13)
            SQL = SQL + "               SUM(ValorCofins) AS CredValorCofins," + Chr(13)
            SQL = SQL + "               SUM(VrIcms) As CredValorIcms," + Chr(13)
            SQL = SQL + "               0 AS DebBasePis," + Chr(13)
            SQL = SQL + "               0 AS DebValorPis," + Chr(13)
            SQL = SQL + "               0 AS DebBAseCofins," + Chr(13)
            SQL = SQL + "               0 AS DebValorCofins," + Chr(13)
            SQL = SQL + "               0 AS DebValorIcms" + Chr(13)
            SQL = SQL + "          FROM " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
            SQL = SQL + "         WHERE Empresa = " + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + Chr(13)
            SQL = SQL + "           AND CstPis > '49'" + Chr(13)
            SQL = SQL + "      GROUP BY Empresa" + Chr(13)
            SQL = SQL + "      UNION" + Chr(13)
            SQL = SQL + "        SELECT Empresa," + Chr(13)
            SQL = SQL + "               0 AS CredBasePis," + Chr(13)
            SQL = SQL + "               0 AS CredValorPis," + Chr(13)
            SQL = SQL + "               0 AS CredBAseCofins," + Chr(13)
            SQL = SQL + "               0 AS CredValorCofins," + Chr(13)
            SQL = SQL + "               0 As CredValorIcms," + Chr(13)
            SQL = SQL + "               SUM(PisBase) AS DebBasePis," + Chr(13)
            SQL = SQL + "               SUM(ValorPis) AS DebValorPis," + Chr(13)
            SQL = SQL + "               SUM(CofinsBase) AS DebBaseCofins," + Chr(13)
            SQL = SQL + "               SUM(ValorCofins) As DebValorCofins," + Chr(13)
            SQL = SQL + "               SUM(VrIcms) As DebValorIcms" + Chr(13)
            SQL = SQL + "          From " + "T" + UsuarioCodigo + "_LivConfPisCofinsSinTmp" + Chr(13)
            SQL = SQL + "         WHERE Empresa = " + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + Chr(13)
            SQL = SQL + "           AND CstPis < '50'" + Chr(13)
            SQL = SQL + "      GROUP BY Empresa) A" + Chr(13)
            SQL = SQL + "     GROUP BY Empresa" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        Next A
    End If
    '*****************************************************************************************************************************
End Sub
Public Sub ProcessaTmpPisCofinsSint2()
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSint2TotTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp (" + Chr(13)
    SQL = SQL + "   Empresa       VARCHAR2(2)  NULL," + Chr(13)
    SQL = SQL + "   Tipo          VARCHAR2(1)  NULL," + Chr(13)
    SQL = SQL + "   Registro      VARCHAR2(16) NULL," + Chr(13)
    SQL = SQL + "   Documento     VARCHAR2(10) NULL," + Chr(13)
    SQL = SQL + "   Data          DATE         NULL," + Chr(13)
    SQL = SQL + "   DocumentoEsp  VARCHAR2(5)  NULL," + Chr(13)
    SQL = SQL + "   CFOP          VARCHAR2(4)  NULL," + Chr(13)
    SQL = SQL + "   DocumentoEmi  VARCHAR2(7)  NULL," + Chr(13)
    SQL = SQL + "   Razao         VARCHAR2(80) NULL," + Chr(13)
    SQL = SQL + "   CnpjCpf       VARCHAR2(20) NULL," + Chr(13)
    SQL = SQL + "   Total         NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   Icms          NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   Pis           NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   Cofins        NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   PisBase       NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   CofinsBase    NUMBER(16,4) NULL)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsSint2TotTmp (" + Chr(13)
    SQL = SQL + "   Empresa              VARCHAR2(2)  NULL," + Chr(13)
    SQL = SQL + "   TotCred              NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotCredPis           NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotCredCofins        NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotCredPisBase       NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotCredCofinsBase    NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotDeb               NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotDebPis            NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotDebCofins         NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotDebPisBase        NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotDebCofinsBase     NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotValorPis          NUMBER(16,4) NULL," + Chr(13)
    SQL = SQL + "   TotValorCofins       NUMBER(16,4) NULL)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
   'ENTRADAS
    If ChkTipo(0).Value = 1 Then
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp" + Chr(13)
        SQL = SQL + " SELECT G.Empresa," + Chr(13)
        SQL = SQL + "        'E' AS Tipo," + Chr(13)
        SQL = SQL + "        G.Registro," + Chr(13)
        SQL = SQL + "        G.Documento," + Chr(13)
        SQL = SQL + "        G.Data," + Chr(13)
        SQL = SQL + "        G.DocumentoEspecie," + Chr(13)
        SQL = SQL + "        G.Cfop," + Chr(13)
        SQL = SQL + "        G.DocumentoEmitente," + Chr(13)
        SQL = SQL + "        F.Razao," + Chr(13)
        SQL = SQL + "        F.CnpjCpf," + Chr(13)
        SQL = SQL + "        SUM(I.Total)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase)," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)" + Chr(13)
        SQL = SQL + "   FROM Estgems       G," + Chr(13)
        SQL = SQL + "        EstgemsItem   I," + Chr(13)
        SQL = SQL + "        CadFornecedor F," + Chr(13)
        SQL = SQL + "        CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + "    AND I.Registro = G.Registro" + Chr(13)
        SQL = SQL + "    AND G.Documentoemitente = F.Codigo" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
        SQL = SQL + "    AND P.Codigo = I.Produto" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "    AND G.TipoMovimento IN" + Chr(13)
        SQL = SQL + "            (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "    AND G.TipoGems IN ('1', '2')" + Chr(13)
        SQL = SQL + " GROUP BY G.Empresa," + Chr(13)
        SQL = SQL + "          G.Registro," + Chr(13)
        SQL = SQL + "          G.Documento," + Chr(13)
        SQL = SQL + "          G.Data," + Chr(13)
        SQL = SQL + "          G.DocumentoEspecie," + Chr(13)
        SQL = SQL + "          G.Cfop," + Chr(13)
        SQL = SQL + "          G.DocumentoEmitente," + Chr(13)
        SQL = SQL + "          F.Razao," + Chr(13)
        SQL = SQL + "          F.CnpjCpf" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
   'FATURAMENTO
    If ChkTipo(2).Value = 1 Then
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp" + Chr(13)
        SQL = SQL + " SELECT V.Empresa," + Chr(13)
        SQL = SQL + "        'F' AS Tipo," + Chr(13)
        SQL = SQL + "        V.Registro," + Chr(13)
        SQL = SQL + "        V.Nota," + Chr(13)
        SQL = SQL + "        V.DataPedido," + Chr(13)
        SQL = SQL + "        'FE' AS DocumentoEspecie," + Chr(13)
        SQL = SQL + "        V.Cfop," + Chr(13)
        SQL = SQL + "        V.Destinatario," + Chr(13)
        SQL = SQL + "        D.Nome," + Chr(13)
        SQL = SQL + "        D.Cnpjcpf," + Chr(13)
        SQL = SQL + "        SUM(I.Total)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase)," + Chr(13)
        SQL = SQL + "        SUM(i.CofinsBase)" + Chr(13)
        SQL = SQL + "   FROM VendaPedido     V," + Chr(13)
        SQL = SQL + "        VendaPedidoItem I," + Chr(13)
        SQL = SQL + "        CadDestinatario D," + Chr(13)
        SQL = SQL + "        CadProduto P" + Chr(13)
        SQL = SQL + "  WHERE V.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + "    AND V.Destinatario = D.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + "    AND I.Cfop IN (SELECT Codigo FROM LivCfop)" + Chr(13)
        SQL = SQL + "    AND V.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        SQL = SQL + "    AND V.EntSai = 'S'" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY V.Empresa," + Chr(13)
        SQL = SQL + "          V.Registro," + Chr(13)
        SQL = SQL + "          V.Nota," + Chr(13)
        SQL = SQL + "          V.DataPedido," + Chr(13)
        SQL = SQL + "          V.Cfop," + Chr(13)
        SQL = SQL + "          V.Destinatario," + Chr(13)
        SQL = SQL + "          D.Nome," + Chr(13)
        SQL = SQL + "          D.CnpjCpf" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
   'ECF
    If ChkTipo(4).Value = 1 Then
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp" + Chr(13)
        SQL = SQL + " SELECT V.Empresa," + Chr(13)
        SQL = SQL + "        'F' AS Tipo," + Chr(13)
        SQL = SQL + "        V.Registro," + Chr(13)
        SQL = SQL + "        V.ECF," + Chr(13)
        SQL = SQL + "        V.Data," + Chr(13)
        SQL = SQL + "        'ECF' AS DocumentoEspecie," + Chr(13)
        SQL = SQL + "        V.Cfop," + Chr(13)
        SQL = SQL + "        '0' AS Destinatario," + Chr(13)
        SQL = SQL + "        'CLIENTE FINAL' AS Nome," + Chr(13)
        SQL = SQL + "        NULL," + Chr(13)
        SQL = SQL + "        SUM(I.Total)," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms)," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase)," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)" + Chr(13)
        SQL = SQL + "   FROM VendaEcf          V," + Chr(13)
        SQL = SQL + "        VendaEcfCupomItem I," + Chr(13)
        SQL = SQL + "        VendaEcfCupom     E" + Chr(13)
        SQL = SQL + "  WHERE V.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + "    AND I.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND I.Cupom = E.Cupom" + Chr(13)
        SQL = SQL + "    AND I.Registro = V.Registro" + Chr(13)
        SQL = SQL + "    AND E.Registro = V.Registro" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "V.Empresa") + Chr(13)
        SQL = SQL + "    AND I.Total > 0" + Chr(13)
        SQL = SQL + "     AND E.Situacao = " + MSqlStr("00") + Chr(13)
        SQL = SQL + " GROUP BY V.Empresa," + Chr(13)
        SQL = SQL + "          V.Registro," + Chr(13)
        SQL = SQL + "          V.ECF," + Chr(13)
        SQL = SQL + "          V.Data," + Chr(13)
        SQL = SQL + "          V.Cfop" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
   'TOTALIZADOR
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivPisCofinsSint2TotTmp" + Chr(13)
        SQL = SQL + "SELECT Empresa" + Chr(13)
        SQL = SQL + "       ,SUM(TotCred)" + Chr(13)
        SQL = SQL + "       ,SUM(TotCredPis)" + Chr(13)
        SQL = SQL + "       ,SUM(TotCredCofins)" + Chr(13)
        SQL = SQL + "       ,SUM(TotCredPisBase)" + Chr(13)
        SQL = SQL + "       ,SUM(TotCredCofinsBase)" + Chr(13)
        SQL = SQL + "       ,SUM(TotDeb)" + Chr(13)
        SQL = SQL + "       ,SUM(TotDebPis)" + Chr(13)
        SQL = SQL + "       ,SUM(TotDebCofins)" + Chr(13)
        SQL = SQL + "       ,SUM(TotDebPisBase)" + Chr(13)
        SQL = SQL + "       ,SUM(TotDebCofinsBase)" + Chr(13)
        SQL = SQL + "       ,ABS(SUM(TotDebPis - TotCredPis)) AS TotValorPis" + Chr(13)
        SQL = SQL + "       ,ABS(SUM(TotDebCofins - TotCredCofins)) AS TotValorCofins" + Chr(13)
        SQL = SQL + "  FROM (SELECT Empresa" + Chr(13)
        SQL = SQL + "               ,SUM(Total) AS TotCred" + Chr(13)
        SQL = SQL + "               ,SUM(Pis) AS TotCredPis" + Chr(13)
        SQL = SQL + "               ,SUM(Cofins) AS TotCredCofins" + Chr(13)
        SQL = SQL + "               ,SUM(PisBase) AS TotCredPisBase" + Chr(13)
        SQL = SQL + "               ,SUM(CofinsBase) AS TotCredCofinsBase" + Chr(13)
        SQL = SQL + "               ,0 AS TotDeb" + Chr(13)
        SQL = SQL + "               ,0 AS TotDebPis" + Chr(13)
        SQL = SQL + "               ,0 AS TotDebCofins" + Chr(13)
        SQL = SQL + "               ,0 AS TotDebPisBase" + Chr(13)
        SQL = SQL + "               ,0 AS TotDebCofinsBase" + Chr(13)
        SQL = SQL + "         FROM " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp" + Chr(13)
        SQL = SQL + "          WHERE Tipo = 'E'" + Chr(13)
        SQL = SQL + "            AND Empresa = " + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + Chr(13)
        SQL = SQL + "        GROUP BY Empresa" + Chr(13)
        SQL = SQL + "        UNION" + Chr(13)
        SQL = SQL + "        SELECT Empresa" + Chr(13)
        SQL = SQL + "               ,0 AS TotCred" + Chr(13)
        SQL = SQL + "               ,0 AS TotCredPis" + Chr(13)
        SQL = SQL + "               ,0 AS TotCredCofins" + Chr(13)
        SQL = SQL + "               ,0 AS TotCredPisBase" + Chr(13)
        SQL = SQL + "               ,0 AS TotCredCofinsBase" + Chr(13)
        SQL = SQL + "               ,SUM(Total) AS TotDeb" + Chr(13)
        SQL = SQL + "               ,SUM(Pis) AS TotDebPis" + Chr(13)
        SQL = SQL + "               ,SUM(Cofins) AS TotDebCofins" + Chr(13)
        SQL = SQL + "               ,SUM(PisBase) AS TotDebPisBase" + Chr(13)
        SQL = SQL + "               ,SUM(CofinsBase) AS TotDebCofinsBase" + Chr(13)
        SQL = SQL + "         FROM " + "T" + UsuarioCodigo + "_LivPisCofinsSint2Tmp" + Chr(13)
        SQL = SQL + "          WHERE tipo = 'F'" + Chr(13)
        SQL = SQL + "            AND Empresa = " + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + Chr(13)
        SQL = SQL + "       GROUP BY Empresa)" + Chr(13)
        SQL = SQL + "       GROUP BY Empresa" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Next A
End Sub
Private Sub CmdEmpresaTodas_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdEmpresaNenhum_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub


