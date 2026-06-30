VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelPisCofinsGems 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios Diversos de Entradas  Livros Fiscais Pis e Cofins"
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
   Icon            =   "FrmLivRelPisCofinsGems.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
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
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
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
         Left            =   2550
         MaxLength       =   10
         TabIndex        =   15
         Top             =   4260
         Width           =   1200
      End
      Begin VB.Frame Frame1 
         Height          =   6100
         Left            =   4650
         TabIndex        =   1
         Top             =   150
         Width           =   6705
         Begin VB.PictureBox CmdEmpresaNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3360
            Picture         =   "FrmLivRelPisCofinsGems.frx":030A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   5
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   2730
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3060
            Picture         =   "FrmLivRelPisCofinsGems.frx":04D4
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   4
            ToolTipText     =   "Selecionar Todos"
            Top             =   2730
            Width           =   300
         End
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
            TabIndex        =   3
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
            TabIndex        =   7
            Top             =   3390
            Width           =   5000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   800
            TabIndex        =   2
            Top             =   240
            Width           =   4995
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   800
            TabIndex        =   6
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
         Left            =   3000
         TabIndex        =   14
         ToolTipText     =   "Sair"
         Top             =   5760
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelPisCofinsGems.frx":069E
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   450
         Left            =   100
         TabIndex        =   13
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5760
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2469
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelPisCofinsGems.frx":09B8
      End
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   100
         TabIndex        =   8
         Top             =   5100
         Width           =   4395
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
            TabIndex        =   10
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   12
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   195
            Left            =   240
            TabIndex        =   9
            Top             =   210
            Width           =   705
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   11
            Top             =   200
            Width           =   105
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   120
         Top             =   4770
         Visible         =   0   'False
         Width           =   4380
         _ExtentX        =   7726
         _ExtentY        =   503
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   192
         Picture         =   "FrmLivRelPisCofinsGems.frx":0CD2
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   3795
         Left            =   120
         TabIndex        =   16
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4305
         _Version        =   65536
         _ExtentX        =   7594
         _ExtentY        =   6703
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
            Height          =   3200
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   360
            Width           =   4035
         End
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         Height          =   210
         Left            =   630
         TabIndex        =   18
         Top             =   4260
         Width           =   1185
      End
   End
End
Attribute VB_Name = "FrmLivRelPisCofinsGems"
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
        If TblCons("Codigo") <> TblWorkEmp("Empresa") Then
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        Else
            ListaEmpresaSelecionado.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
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
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Close #1
    End If
    Open Arq For Input As #1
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
    Close #1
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
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA VARCHAR2(2),"
    SQL = SQL + " PERIODO VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + ","
        SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA VARCHAR2(2),"
    SQL = SQL + " PERIODO VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + ","
        SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    Me.Caption = "Gerando LivPisCofinsGemsRel ..."
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsGemsRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "  SELECT"
    SQL = SQL + "  LivPisCofinsGems.Registro,"
    SQL = SQL + "  LivPisCofins.Empresa,"
    SQL = SQL + "  LivPisCofinsGems.Gems,"
    SQL = SQL + "  LivPisCofinsGems.PisBase,"
    SQL = SQL + "  LivPisCofinsGems.PisImposto,"
    SQL = SQL + "  LivPisCofinsGems.CofinsBase,"
    SQL = SQL + "  LivPisCofinsGems.CofinsImposto,"
    SQL = SQL + "  LivPisCofinsGems.Tributado,"
    SQL = SQL + "  LivPisCofinsGems.Isento,"
    SQL = SQL + "  LivPisCofinsGems.St,"
    SQL = SQL + "  LivPisCofinsGems.ValorContabil,"
    SQL = SQL + "  LivPisCofinsGems.Ipi,"
    SQL = SQL + "  LivPisCofinsGems.IcmsSt,"
    SQL = SQL + "  LivPisCofinsGems.Outras"
    SQL = SQL + "  FROM"
    SQL = SQL + "  LivPisCofins,"
    SQL = SQL + "  LivPisCofinsGems"
    SQL = SQL + "  WHERE"
    SQL = SQL + "  LivPisCofins.Registro = LivPisCofinsGems.Registro"
    SQL = SQL + "  AND"
    SQL = SQL + "  LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax)
    SQL = SQL + "  AND"
    SQL = SQL + "  LivPisCofins.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsGemsRel AS " + Chr(13) + SQL + " UNION " + SQL
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indice ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivPisCofinsGemsRel ON " + "T" + UsuarioCodigo + "_LivPisCofinsGemsRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando LivPisCofinsGemsIcmsRel ..."
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsGemsIcmsRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "  SELECT"
    SQL = SQL + "  LivPisCofinsGemsIcms.Registro,"
    SQL = SQL + "  LivPisCofins.Empresa,"
    SQL = SQL + "  LivPisCofinsGemsIcms.Gems,"
    SQL = SQL + "  LivPisCofinsGemsIcms.PisBase,"
    SQL = SQL + "  LivPisCofinsGemsIcms.PisImposto,"
    SQL = SQL + "  LivPisCofinsGemsIcms.CofinsBase,"
    SQL = SQL + "  LivPisCofinsGemsIcms.CofinsImposto,"
    SQL = SQL + "  LivPisCofinsGemsIcms.Tributado,"
    SQL = SQL + "  LivPisCofinsGemsIcms.Isento,"
    SQL = SQL + "  LivPisCofinsGemsIcms.St,"
    SQL = SQL + "  LivPisCofinsGemsIcms.ValorContabil,"
    SQL = SQL + "  LivPisCofinsGemsIcms.Ipi,"
    SQL = SQL + "  LivPisCofinsGemsIcms.IcmsSt,"
    SQL = SQL + "  LivPisCofinsGemsIcms.Outras"
    SQL = SQL + "  FROM"
    SQL = SQL + "  LivPisCofins,"
    SQL = SQL + "  LivPisCofinsGemsIcms"
    SQL = SQL + "  WHERE"
    SQL = SQL + "  LivPisCofins.Registro = LivPisCofinsGemsIcms.Registro"
    SQL = SQL + "  AND"
    SQL = SQL + "  LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax)
    SQL = SQL + "  AND"
    SQL = SQL + "  LivPisCofins.Empresa IN ("
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " , "
        End If
        SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2))
    Next A
    SQL = SQL + " ) " + Chr(13)
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsGemsIcmsRel AS " + Chr(13) + SQL + " UNION " + SQL
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indice ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivPisCofinsGemsIcmsRel ON " + "T" + UsuarioCodigo + "_LivPisCofinsGemsIcmsRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = "Registro de Saidas - " + Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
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
    '****************************************************************************************************************************
    SQL = "UPDATE  " + "T" + UsuarioCodigo + "_LivPagina  SET Pagina = " + MSqlStr(CStr(TxtUltPagina - 1))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
