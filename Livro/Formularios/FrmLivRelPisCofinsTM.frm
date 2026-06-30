VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelPisCofinsTM 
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
   Icon            =   "FrmLivRelPisCofinsTM.frx":0000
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
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2790
         Picture         =   "FrmLivRelPisCofinsTM.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   5760
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   120
         Picture         =   "FrmLivRelPisCofinsTM.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   5760
         Width           =   1800
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   150
         Picture         =   "FrmLivRelPisCofinsTM.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   32
         ToolTipText     =   "Iniciar Filtro"
         Top             =   4080
         Width           =   4380
      End
      Begin VB.Frame Frame2 
         Height          =   645
         Left            =   150
         TabIndex        =   3
         Top             =   2760
         Width           =   4305
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Ecf"
            Height          =   225
            Index           =   4
            Left            =   3360
            TabIndex        =   8
            Top             =   270
            Value           =   1  'Checked
            Width           =   765
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Dev.Faturamento"
            Height          =   225
            Index           =   3
            Left            =   1650
            TabIndex        =   7
            Top             =   360
            Value           =   1  'Checked
            Width           =   1785
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Faturamento"
            Height          =   225
            Index           =   2
            Left            =   1650
            TabIndex        =   6
            Top             =   150
            Value           =   1  'Checked
            Width           =   1305
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Dev.Clientes"
            Height          =   225
            Index           =   1
            Left            =   120
            TabIndex        =   5
            Top             =   360
            Value           =   1  'Checked
            Width           =   1365
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Compras/Desp"
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   4
            Top             =   150
            Value           =   1  'Checked
            Width           =   1400
         End
      End
      Begin VB.CheckBox ChkUnificar 
         Caption         =   "Unificar VendaPedido e VendaEcf "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   600
         TabIndex        =   11
         Top             =   3810
         Width           =   3255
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
         Left            =   2520
         MaxLength       =   10
         TabIndex        =   10
         Top             =   3465
         Width           =   1200
      End
      Begin VB.Frame Frame1 
         Height          =   6100
         Left            =   4650
         TabIndex        =   17
         Top             =   150
         Width           =   6705
         Begin VB.PictureBox CmdTipoMovimentoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3420
            Picture         =   "FrmLivRelPisCofinsTM.frx":0EA8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   29
            ToolTipText     =   "Filtrar"
            Top             =   4380
            Width           =   300
         End
         Begin VB.PictureBox CmdTipoMovimentoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3120
            Picture         =   "FrmLivRelPisCofinsTM.frx":1072
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   28
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   4380
            Width           =   300
         End
         Begin VB.PictureBox CmdTipoMovimentoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2820
            Picture         =   "FrmLivRelPisCofinsTM.frx":123C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   27
            ToolTipText     =   "Selecionar Todos"
            Top             =   4380
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2820
            Picture         =   "FrmLivRelPisCofinsTM.frx":1406
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   20
            ToolTipText     =   "Selecionar Todos"
            Top             =   1400
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3120
            Picture         =   "FrmLivRelPisCofinsTM.frx":15D0
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   21
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   1400
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3420
            Picture         =   "FrmLivRelPisCofinsTM.frx":179A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   22
            ToolTipText     =   "Filtrar"
            Top             =   1400
            Width           =   300
         End
         Begin VB.ListBox ListaTipoMovimentoSelecionado 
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
            Height          =   1110
            Left            =   800
            Sorted          =   -1  'True
            TabIndex        =   31
            Top             =   4940
            Width           =   5000
         End
         Begin VB.ListBox ListaTipoMovimento 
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
            Height          =   1110
            Left            =   800
            Sorted          =   -1  'True
            TabIndex        =   26
            Top             =   3290
            Width           =   5000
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
            Height          =   1110
            Left            =   800
            Sorted          =   -1  'True
            TabIndex        =   19
            Top             =   310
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
            Height          =   1110
            Left            =   800
            Sorted          =   -1  'True
            TabIndex        =   24
            Top             =   1940
            Width           =   5000
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   800
            TabIndex        =   30
            Top             =   4710
            Width           =   4995
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "TIPO DE MOVIMENTO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   800
            TabIndex        =   25
            Top             =   3090
            Width           =   4995
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   800
            TabIndex        =   18
            Top             =   120
            Width           =   4995
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   800
            TabIndex        =   23
            Top             =   1710
            Width           =   4995
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2100
         Top             =   5790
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
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   150
         TabIndex        =   12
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
            TabIndex        =   14
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   16
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   210
            Left            =   240
            TabIndex        =   13
            Top             =   210
            Width           =   675
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   15
            Top             =   195
            Width           =   120
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   150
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
         Picture         =   "FrmLivRelPisCofinsTM.frx":1964
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   2565
         Left            =   150
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4305
         _Version        =   65536
         _ExtentX        =   7594
         _ExtentY        =   4524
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
            Height          =   2040
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
         Height          =   210
         Left            =   600
         TabIndex        =   9
         Top             =   3465
         Width           =   1185
      End
   End
End
Attribute VB_Name = "FrmLivRelPisCofinsTM"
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
    CmdImpOK.Enabled = False
    Me.Show
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub ChkTipo_Click(Index As Integer)
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
End Sub
'*********************************************************************************************************************************
'************************************************** FILTRAR **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    CarregaEmpresa
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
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
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresa.RemoveItem (ListaEmpresa.ListIndex)
    ListaEmpresaSelecionado.AddItem (Lista)
    ListaEmpresa.SetFocus
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    ListaEmpresaSelecionado.RemoveItem (ListaEmpresaSelecionado.ListIndex)
    ListaEmpresaSelecionado.SetFocus
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresa_Click()
    LblDisp = ListaEmpresa
End Sub
Private Sub ListaEmpresaSelecionado_Click()
    LblDisp = ListaEmpresaSelecionado
End Sub
Private Sub CmdEmpresaTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpresaNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub CmdEmpresaOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Empresa ...", vbExclamation, "Atenção ! ! !"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + Chr(13)
    SQL = SQL + " (Empresa   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '****************************************************************************************************************************
    Call SqlLdrCtl(UsuarioOracle, "FiltroEmpresaTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        Print #SqlLdrBuf, Left(ListaEmpresaSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Empresa ON " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaTipoMovimento
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** TipoMovimento ****************************************************************
'*********************************************************************************************************************************
Private Sub CarregaTipoMovimento()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.Clear
    '****************************************************************************************************************************
    Okk = False
    SQL = ""
    If ChkTipo(0).Value = 1 Then
        SQL = SQL + "  SELECT EstGems.TipoMovimento AS Codigo,CadTipoMovimento.Nome AS Nome " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " CadTipoMovimento," + Chr(13)
        SQL = SQL + " EstGems," + Chr(13)
        SQL = SQL + " LivPisCofins," + Chr(13)
        SQL = SQL + " LivPisCofinsGems" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " LivPisCofins.Registro = LivPisCofinsGems.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofinsGems.Gems = EstGems.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " EstGems.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND"
        SQL = SQL + " LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
        SQL = SQL + " GROUP BY TipoMovimento,CadTipoMovimento.Nome" + Chr(13)
        Okk = True
    End If
    If ChkTipo(1).Value = 1 Then
        If Okk = True Then
            SQL = SQL + " UNION " + Chr(13)
        End If
        SQL = SQL + "  SELECT EstGems.TipoMovimento AS Codigo,CadTipoMovimento.Nome AS Nome " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " CadTipoMovimento," + Chr(13)
        SQL = SQL + " EstGems," + Chr(13)
        SQL = SQL + " LivPisCofins," + Chr(13)
        SQL = SQL + " LivPisCofinsPedidoDvCli" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " LivPisCofins.Registro = LivPisCofinsPedidoDvCli.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofinsPedidoDvCli.GemsDV = EstGems.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " EstGems.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND"
        SQL = SQL + " LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
        SQL = SQL + " GROUP BY TipoMovimento,CadTipoMovimento.Nome"
        Okk = True
    End If
    If ChkTipo(2).Value = 1 Then
        If Okk = True Then
            SQL = SQL + " UNION " + Chr(13)
        End If
        SQL = SQL + "  SELECT VendaPedido.TipoMovimento AS Codigo,CadTipoMovimento.Nome AS Nome " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " CadTipoMovimento," + Chr(13)
        SQL = SQL + " VendaPedido," + Chr(13)
        SQL = SQL + " LivPisCofins," + Chr(13)
        SQL = SQL + " LivPisCofinsPedido" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " LivPisCofins.Registro = LivPisCofinsPedido.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofinsPedido.Pedido = VendaPedido.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " VendaPedido.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND"
        SQL = SQL + " LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
        SQL = SQL + " GROUP BY TipoMovimento,CadTipoMovimento.Nome" + Chr(13)
        Okk = True
    End If
    If ChkTipo(3).Value = 1 Then
        If Okk = True Then
            SQL = SQL + " UNION " + Chr(13)
        End If
        SQL = SQL + "  SELECT VendaPedido.TipoMovimento AS Codigo,CadTipoMovimento.Nome AS Nome " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " CadTipoMovimento," + Chr(13)
        SQL = SQL + " VendaPedido," + Chr(13)
        SQL = SQL + " LivPisCofins," + Chr(13)
        SQL = SQL + " LivPisCofinsPedidoDV" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " LivPisCofins.Registro = LivPisCofinsPedidoDV.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofinsPedidoDV.PedidoDV = VendaPedido.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " VendaPedido.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND"
        SQL = SQL + " LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
        SQL = SQL + " GROUP BY TipoMovimento,CadTipoMovimento.Nome"
        Okk = True
    End If
    If ChkTipo(4).Value = 1 Then
        If Okk = True Then
            SQL = SQL + " UNION " + Chr(13)
        End If
        SQL = SQL + "  SELECT VendaEcf.TipoMovimento AS Codigo,CadTipoMovimento.Nome AS Nome " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " CadTipoMovimento," + Chr(13)
        SQL = SQL + " VendaEcf," + Chr(13)
        SQL = SQL + " LivPisCofins," + Chr(13)
        SQL = SQL + " LivPisCofinsEcf" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " LivPisCofins.Registro = LivPisCofinsEcf.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofinsEcf.Ecf = VendaEcf.Registro" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " VendaEcf.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND"
        SQL = SQL + " LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
        SQL = SQL + " GROUP BY TipoMovimento,CadTipoMovimento.Nome" + Chr(13)
        Okk = True
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaTipoMovimento.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaTipoMovimento_DblClick()
    Lista = ListaTipoMovimento
    If Lista = "" Then Exit Sub
    ListaTipoMovimento.RemoveItem (ListaTipoMovimento.ListIndex)
    ListaTipoMovimentoSelecionado.AddItem (Lista)
    ListaTipoMovimento.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaTipoMovimentoSelecionado_DblClick()
    Lista = ListaTipoMovimentoSelecionado
    If Lista = "" Then Exit Sub
    ListaTipoMovimento.AddItem (Lista)
    ListaTipoMovimentoSelecionado.RemoveItem (ListaTipoMovimentoSelecionado.ListIndex)
    ListaTipoMovimentoSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaTipoMovimento_Click()
    LblDisp = ListaTipoMovimento
End Sub
Private Sub ListaTipoMovimentoSelecionado_Click()
    LblDisp = ListaTipoMovimentoSelecionado
End Sub
Private Sub CmdTipoMovimentoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaTipoMovimento.ListCount - 1
        ListaTipoMovimentoSelecionado.AddItem (ListaTipoMovimento.List(A))
    Next A
    ListaTipoMovimento.Clear
    ListaTipoMovimentoSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdTipoMovimentoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        ListaTipoMovimento.AddItem (ListaTipoMovimentoSelecionado.List(A))
    Next A
    ListaTipoMovimentoSelecionado.Clear
    ListaTipoMovimento.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdTipoMovimentoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaTipoMovimentoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma TipoMovimento ...", vbExclamation, "Atenção ! ! !"
        ListaTipoMovimento.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp" + Chr(13)
    SQL = SQL + " (TipoMovimento   VARCHAR2(3))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroTipoMovimentoTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaTipoMovimentoSelecionado.ListCount - 1
        Print #SqlLdrBuf, Left(ListaTipoMovimentoSelecionado.List(A), 3)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '****************************************************************************************************************************
    SQL = " CREATE INDEX TipoMovimento ON " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp (TipoMovimento) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaRelatorio
    CmdImpOK.Enabled = True
    '****************************************************************************************************************************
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
Private Sub CarregaRelatorio()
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
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsGemsRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "  SELECT" + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.Registro," + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.Gems," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.PisBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.PisImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.CofinsBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.CofinsImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.Tributado," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.Isento," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.St," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.ValorContabil," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.Ipi," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.IcmsSt," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.Outras" + Chr(13)
    SQL = SQL + "  FROM" + Chr(13)
    SQL = SQL + "  LivPisCofins," + Chr(13)
    SQL = SQL + "  LivPisCofinsGems" + Chr(13)
    SQL = SQL + "  WHERE" + Chr(13)
    SQL = SQL + "  LivPisCofins.Registro = LivPisCofinsGems.Registro" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofinsGems.Gems IN (SELECT Registro FROM EstGems" + Chr(13)
    SQL = SQL + "                            WHERE" + Chr(13)
    SQL = SQL + "                            TipoMovimento IN (SELECT TipoMovimento FROM " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp" + ")" + Chr(13)
    SQL = SQL + "                           )" + Chr(13)
    If ChkTipo(0).Value = 0 Then
        SQL = SQL + "  AND" + Chr(13)
        SQL = SQL + "  LivPisCofins.Registro = " + MSqlStr("NENHUM")
    End If
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsGemsRel AS " + Chr(13) + SQL + " UNION " + SQL
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indice ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivPisCofinsGemsRel ON " + "T" + UsuarioCodigo + "_LivPisCofinsGemsRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoDvCliRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "  SELECT" + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.Registro," + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.Pedido AS Pedido," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.PisBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.PisImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.CofinsBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.CofinsImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.Tributado," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.Isento," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.St," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.ValorContabil," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.Ipi," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.IcmsSt," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.Outras" + Chr(13)
    SQL = SQL + "  FROM" + Chr(13)
    SQL = SQL + "  LivPisCofins," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli" + Chr(13)
    SQL = SQL + "  WHERE" + Chr(13)
    SQL = SQL + "  LivPisCofins.Registro = LivPisCofinsPedidoDvCli.Registro" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDvCli.GemsDv IN (SELECT Registro FROM EstGems" + Chr(13)
    SQL = SQL + "                                WHERE" + Chr(13)
    SQL = SQL + "                                TipoMovimento IN (SELECT TipoMovimento FROM " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp" + ")" + Chr(13)
    SQL = SQL + "                               )" + Chr(13)
    If ChkTipo(1).Value = 0 Then
        SQL = SQL + "  AND" + Chr(13)
        SQL = SQL + "  LivPisCofins.Registro = " + MSqlStr("NENHUM")
    End If
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoDvCliRel AS " + Chr(13) + SQL + " UNION " + SQL
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indice ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivPisCofinsPedidoDvCliRel ON " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoDvCliRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "  SELECT" + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.Registro," + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.Pedido," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.PisBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.PisImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.CofinsBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.CofinsImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.Tributado," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.Isento," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.St," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.ValorContabil," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.Ipi," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.IcmsSt," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.Outras" + Chr(13)
    SQL = SQL + "  FROM" + Chr(13)
    SQL = SQL + "  LivPisCofins," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido" + Chr(13)
    SQL = SQL + "  WHERE" + Chr(13)
    SQL = SQL + "  LivPisCofins.Registro = LivPisCofinsPedido.Registro" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofinsPedido.Pedido IN (SELECT Registro FROM VendaPedido" + Chr(13)
    SQL = SQL + "                                WHERE" + Chr(13)
    SQL = SQL + "                                TipoMovimento IN (SELECT TipoMovimento FROM " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp" + ")" + Chr(13)
    SQL = SQL + "                               )" + Chr(13)
    If ChkTipo(2).Value = 0 Then
        SQL = SQL + "  AND" + Chr(13)
        SQL = SQL + "  LivPisCofins.Registro = " + MSqlStr("NENHUM")
    End If
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoRel AS " + Chr(13) + SQL + " UNION " + SQL
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indice ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivPisCofinsPedidoRel ON " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoDvRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "  SELECT" + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.Registro," + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.PedidoDv AS Pedido," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.PisBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.PisImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.CofinsBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.CofinsImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.Tributado," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.Isento," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.St," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.ValorContabil," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.Ipi," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.IcmsSt," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.Outras" + Chr(13)
    SQL = SQL + "  FROM" + Chr(13)
    SQL = SQL + "  LivPisCofins," + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv" + Chr(13)
    SQL = SQL + "  WHERE" + Chr(13)
    SQL = SQL + "  LivPisCofins.Registro = LivPisCofinsPedidoDv.Registro" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofinsPedidoDv.PedidoDv IN (SELECT Registro FROM VendaPedido" + Chr(13)
    SQL = SQL + "                                    WHERE" + Chr(13)
    SQL = SQL + "                                    TipoMovimento IN (SELECT TipoMovimento FROM " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp" + ")" + Chr(13)
    SQL = SQL + "                                    )" + Chr(13)
    If ChkTipo(3).Value = 0 Then
        SQL = SQL + "  AND" + Chr(13)
        SQL = SQL + "  LivPisCofins.Registro = " + MSqlStr("NENHUM")
    End If
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoDvRel AS " + Chr(13) + SQL + " UNION " + SQL
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indice ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivPisCofinsPedidoDvRel ON " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoDvRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsEcfRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "  SELECT" + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.Registro," + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.Ecf," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.PisBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.PisImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.CofinsBase," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.CofinsImposto," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.Tributado," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.Isento," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.St," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.ValorContabil," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.Ipi," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.IcmsSt," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.Outras" + Chr(13)
    SQL = SQL + "  FROM" + Chr(13)
    SQL = SQL + "  LivPisCofins," + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf" + Chr(13)
    SQL = SQL + "  WHERE" + Chr(13)
    SQL = SQL + "  LivPisCofins.Registro = LivPisCofinsEcf.Registro" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofins.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "  AND" + Chr(13)
    SQL = SQL + "  LivPisCofinsEcf.Ecf IN (SELECT Registro FROM VendaEcf" + Chr(13)
    SQL = SQL + "                          WHERE" + Chr(13)
    SQL = SQL + "                          TipoMovimento IN (SELECT TipoMovimento FROM " + "T" + UsuarioCodigo + "_FiltroTipoMovimentoTmp" + ")" + Chr(13)
    SQL = SQL + "                         )" + Chr(13)
    If ChkTipo(2).Value = 0 Then
        SQL = SQL + "  AND" + Chr(13)
        SQL = SQL + "  LivPisCofins.Registro = " + MSqlStr("NENHUM")
    End If
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivPisCofinsEcfRel AS " + Chr(13) + SQL + " UNION " + SQL
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indice ..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX LivPisCofinsEcfRel ON " + "T" + UsuarioCodigo + "_LivPisCofinsEcfRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkUnificar.Value = 1 Then
        SQL = "INSERT INTO  " + "T" + UsuarioCodigo + "_LivPisCofinsPedidoRel"
        SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivPisCofinsEcfRel"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DELETE " + "T" + UsuarioCodigo + "_LivPisCofinsEcfRel"
        AbreTabela.SqlSELECT (SQL)
    End If
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}":  Exit Sub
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
