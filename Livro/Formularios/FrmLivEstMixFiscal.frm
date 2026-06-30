VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivEstMixFiscal 
   Caption         =   "Cadastro do Mix Fiscal"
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
   Icon            =   "FrmLivEstMixFiscal.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraSelect 
      Height          =   6255
      Left            =   10920
      TabIndex        =   21
      Top             =   5940
      Width           =   11355
      _Version        =   65536
      _ExtentX        =   20029
      _ExtentY        =   11033
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   120
         Top             =   5430
         Visible         =   0   'False
         Width           =   11100
         _ExtentX        =   19579
         _ExtentY        =   503
         BackColor       =   16777215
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
         Picture         =   "FrmLivEstMixFiscal.frx":08CA
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3060
         Left            =   3450
         Picture         =   "FrmLivEstMixFiscal.frx":08E6
         Top             =   960
         Width           =   4560
      End
   End
   Begin VB.Frame FrameGeral 
      Height          =   6255
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      Begin Threed.SSFrame FraExcluir 
         Height          =   6300
         Left            =   0
         TabIndex        =   22
         Top             =   0
         Visible         =   0   'False
         Width           =   11400
         _Version        =   65536
         _ExtentX        =   20108
         _ExtentY        =   11112
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Lucida Console"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.ListBox ListaLetra 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   840
            Left            =   900
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   31
            Top             =   5400
            Width           =   2895
         End
         Begin VB.CheckBox ChkTodosExcluir 
            Height          =   210
            Left            =   165
            TabIndex        =   23
            Top             =   270
            Width           =   200
         End
         Begin VB.ListBox ListaExcluir 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4935
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   25
            Top             =   480
            Width           =   11145
         End
         Begin Threed.SSCommand CmdExcluirGravar 
            Height          =   600
            Left            =   3870
            TabIndex        =   26
            ToolTipText     =   "Excluir da Tabela - Portanto os Marcados aparecerão no Relatório se Estoque for Maior que Zero"
            Top             =   5500
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   1058
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivEstMixFiscal.frx":2854
         End
         Begin Threed.SSCommand CmdExcluirClasSetor 
            Height          =   600
            Left            =   5340
            TabIndex        =   27
            Top             =   5500
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   1058
            _StockProps     =   78
            Caption         =   "Filtrar por Setor"
            Outline         =   0   'False
            Picture         =   "FrmLivEstMixFiscal.frx":312E
         End
         Begin Threed.SSCommand CmdExcluirClasGrupo 
            Height          =   600
            Left            =   6840
            TabIndex        =   28
            Top             =   5500
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   1058
            _StockProps     =   78
            Caption         =   "Filtrar por Grupo"
            Outline         =   0   'False
            Picture         =   "FrmLivEstMixFiscal.frx":36C8
         End
         Begin Threed.SSCommand CmdExcluirClasProduto 
            Height          =   600
            Left            =   8340
            TabIndex        =   29
            Top             =   5500
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   1058
            _StockProps     =   78
            Caption         =   "Filtrar por Produto"
            Outline         =   0   'False
            Picture         =   "FrmLivEstMixFiscal.frx":3C62
         End
         Begin Threed.SSCommand CmdExcluirSair 
            Height          =   600
            Left            =   9840
            TabIndex        =   30
            ToolTipText     =   "Sair"
            Top             =   5500
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   1058
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivEstMixFiscal.frx":41FC
         End
         Begin VB.Label LblLetra 
            Caption         =   "&Letra :"
            Height          =   315
            Left            =   150
            TabIndex        =   32
            Top             =   5580
            Width           =   705
         End
         Begin VB.Label LblExcluir 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "MARCAR OS PRODUTOS QUE SERÃO EXCLUIDOS DO MIX-OS EXCLUIDOS APARECERÃO NOS RELATÓRIOS E MODELO 3"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   225
            Left            =   120
            TabIndex        =   24
            Top             =   240
            Width           =   11205
         End
      End
      Begin VB.CheckBox ChkTodosProduto 
         Height          =   210
         Left            =   200
         TabIndex        =   20
         Top             =   1710
         Width           =   200
      End
      Begin VB.Frame Frame3 
         Height          =   1485
         Left            =   3390
         TabIndex        =   14
         Top             =   120
         Width           =   3900
         Begin VB.CheckBox ChkTodosSetor 
            Height          =   210
            Left            =   90
            TabIndex        =   19
            Top             =   180
            Width           =   200
         End
         Begin VB.ListBox ListaSetor 
            BackColor       =   &H80000018&
            Height          =   1020
            Left            =   45
            Style           =   1  'Checkbox
            TabIndex        =   15
            Top             =   420
            Width           =   3850
         End
         Begin VB.Label LblGrupo 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SETOR"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   45
            TabIndex        =   16
            Top             =   150
            Width           =   3850
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1485
         Left            =   7320
         TabIndex        =   11
         Top             =   120
         Width           =   3850
         Begin VB.CheckBox ChkTodosGrupo 
            Height          =   210
            Left            =   90
            TabIndex        =   18
            Top             =   180
            Width           =   200
         End
         Begin VB.ListBox ListaGrupo 
            BackColor       =   &H80000018&
            Height          =   1020
            Left            =   45
            Style           =   1  'Checkbox
            TabIndex        =   12
            Top             =   420
            Width           =   3750
         End
         Begin VB.Label LblSetor 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "GRUPO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   45
            TabIndex        =   13
            Top             =   150
            Width           =   3750
         End
      End
      Begin VB.ListBox ListaProduto 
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
         Height          =   3375
         Left            =   150
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   9
         Top             =   1900
         Width           =   11000
      End
      Begin VB.Frame Frame1 
         Height          =   1485
         Left            =   150
         TabIndex        =   1
         Top             =   120
         Width           =   3195
         Begin VB.CheckBox ChkTodosEmpresa 
            Height          =   210
            Left            =   90
            TabIndex        =   17
            Top             =   180
            Width           =   200
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            Height          =   1020
            Left            =   45
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   2
            Top             =   420
            Width           =   3100
         End
         Begin VB.Label LblEmpresa 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESA"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   45
            TabIndex        =   3
            Top             =   150
            Width           =   3100
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10950
         Top             =   5940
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
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   600
         Left            =   8880
         TabIndex        =   8
         ToolTipText     =   "Sair"
         Top             =   5490
         Width           =   2205
         _Version        =   65536
         _ExtentX        =   3881
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivEstMixFiscal.frx":4516
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   4500
         TabIndex        =   6
         ToolTipText     =   "Verificar os Marcados"
         Top             =   5490
         Width           =   2200
         _Version        =   65536
         _ExtentX        =   3881
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivEstMixFiscal.frx":4830
      End
      Begin Threed.SSCommand CmdAnalisar 
         Height          =   600
         Left            =   2300
         TabIndex        =   5
         ToolTipText     =   "Gravar"
         Top             =   5490
         Width           =   2200
         _Version        =   65536
         _ExtentX        =   3881
         _ExtentY        =   1058
         _StockProps     =   78
         Enabled         =   0   'False
         Outline         =   0   'False
         Picture         =   "FrmLivEstMixFiscal.frx":4B4A
      End
      Begin Threed.SSCommand CmdProduto 
         Height          =   600
         Left            =   90
         TabIndex        =   4
         ToolTipText     =   "Produtos"
         Top             =   5490
         Width           =   2200
         _Version        =   65536
         _ExtentX        =   3881
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivEstMixFiscal.frx":5424
      End
      Begin Threed.SSCommand CmdExcluir 
         Height          =   600
         Left            =   6660
         TabIndex        =   7
         ToolTipText     =   "Excluir Marcados"
         Top             =   5490
         Width           =   2205
         _Version        =   65536
         _ExtentX        =   3881
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivEstMixFiscal.frx":5CFE
      End
      Begin VB.Label LblTitulo 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "MARCAR OS PRODUTOS QUE SERÃO INCLUIDOS NO MIX DE ESTOQUE FISCAL DEMAIS SERÃO EXCLUIDOS"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   200
         Left            =   150
         TabIndex        =   10
         Top             =   1700
         Width           =   11000
      End
   End
End
Attribute VB_Name = "FrmLivEstMixFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Class As Integer
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    FraExcluir.Left = 0
    FraExcluir.Top = 0
    FraExcluir.Visible = False
    '****************************************************************************************************************************
    Class = 0
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " UPDATE CadProduto SET" + Chr(13)
    SQL = SQL + " Nome = TRIM(Nome)," + Chr(13)
    SQL = SQL + " NomeComplementar = TRIM(NomeComplementar)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    For ALoop = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(ALoop), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.Selected(ALoop) = True
           ListaEmpresa.ListIndex = -1
           ListaEmpresa.TopIndex = ALoop
           Exit For
        End If
    Next ALoop
    '****************************************************************************************************************************
    ListaSetor.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadProdutoSetor ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaSetor.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    ListaSetor.ListIndex = -1
    ListaSetor.TopIndex = 0
    ''****************************************************************************************************************************
    'SQL = " DROP TABLE T" + UsuarioCodigo + "_LivEstMixFiscal_Tmp"
    'AbreTabela.SqlSELECT (SQL)
    ''****************************************************************************************************************************
    'SQL = " CREATE TABLE T" + UsuarioCodigo + "_LivEstMixFiscal_Tmp AS" + Chr(13)
    'SQL = SQL + " SELECT DISTINCT Codigo,Empresa,'0000' AS MesAno" + Chr(13)
    'SQL = SQL + " FROM LivEstMixFiscal" + Chr(13)
    'AbreTabela.SqlSELECT (SQL)
    ''****************************************************************************************************************************
    'SQL = " TRUNCATE TABLE LivEstMixFiscal"
    'AbreTabela.SqlSELECT (SQL)
    ''****************************************************************************************************************************
    'SQL = " INSERT INTO LivEstMixFiscal" + Chr(13)
    'SQL = SQL + " SELECT * FROM T" + UsuarioCodigo + "_LivEstMixFiscal_Tmp"
    'AbreTabela.SqlSELECT (SQL)
    ''****************************************************************************************************************************
    'SQL = " DROP TABLE T" + UsuarioCodigo + "_LivEstMixFiscal_Tmp"
    'AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    TxtDatMin = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    TxtDatMax = MDataUlt(Format(TblWorkEmp("Data"), "MMYY"))
    '****************************************************************************************************************************
    FraSelect.Left = FrameGeral.Left
    FraSelect.Top = FrameGeral.Top
    FraSelect.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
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
Private Sub ChkTodosEmpresa_Click()
    ListaEmpresa.Visible = False
    If ChkTodosEmpresa.Value = 1 Then
        For ALoop = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(ALoop) = True
        Next ALoop
    Else
        For ALoop = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(ALoop) = False
        Next ALoop
    End If
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.Visible = True
End Sub
Private Sub ChkTodosSetor_Click()
    ListaSetor.Visible = False
    If ChkTodosSetor.Value = 1 Then
        For ALoop = 0 To ListaSetor.ListCount - 1
            ListaSetor.Selected(ALoop) = True
        Next ALoop
    Else
        For ALoop = 0 To ListaSetor.ListCount - 1
            ListaSetor.Selected(ALoop) = False
            ChkTodosGrupo.Value = False
        Next ALoop
    End If
    ListaSetor.ListIndex = -1
    ListaSetor.TopIndex = 0
    ListaSetor.Visible = True
    CarregaGrupo
End Sub

Private Sub ListaEmpresa_Click()
    '****************************************************************************************************************************
    CmdAnalisar.Enabled = False
    '****************************************************************************************************************************

End Sub

Private Sub ListaSetor_Click()
    If ListaSetor.Visible = False Then Exit Sub
    '****************************************************************************************************************************
    ChkTodosGrupo.Value = Unchecked
    '****************************************************************************************************************************
    CmdAnalisar.Enabled = False
    '****************************************************************************************************************************
    If PLstCount(ListaSetor) = 0 Then Exit Sub
    CarregaGrupo
End Sub
Private Sub CarregaGrupo()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaGrupo.Clear
    ListaProduto.Clear
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadProdutoGrupo" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT Grupo FROM CadProduto"
    SQL = SQL + "                  " + PLstSel("W", ListaSetor, 2, "L", True, "Setor") + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " ORDER BY Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaGrupo.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    ListaGrupo.ListIndex = 0
    ListaGrupo.TopIndex = 0
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ChkTodosGrupo_Click()
    ListaGrupo.Visible = False
    If ChkTodosGrupo.Value = 1 Then
        For ALoop = 0 To ListaGrupo.ListCount - 1
            ListaGrupo.Selected(ALoop) = True
        Next ALoop
    Else
        For ALoop = 0 To ListaGrupo.ListCount - 1
            ListaGrupo.Selected(ALoop) = False
        Next ALoop
    End If
    ListaGrupo.ListIndex = -1
    ListaGrupo.TopIndex = 0
    ListaGrupo.Visible = True
End Sub
Private Sub ListaGrupo_Click()
    If ListaGrupo.Visible = False Then Exit Sub
    '****************************************************************************************************************************
    ListaProduto.Clear
    ChkTodosProduto.Value = Unchecked
    '****************************************************************************************************************************
    CmdAnalisar.Enabled = False
    '****************************************************************************************************************************
    If PLstCount(ListaGrupo) = 0 Then Exit Sub
End Sub
Private Sub CarregaProduto()
    If PLstCount(ListaEmpresa) = 0 Then Exit Sub
    If PLstCount(ListaSetor) = 0 Then Exit Sub
    If PLstCount(ListaGrupo) = 0 Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaProduto.Clear
    '****************************************************************************************************************************
    SQL = " SELECT NomeComplementar,Codigo,DECODE(Ean,'0000000000000',Ean13,Ean) AS Ean FROM CadProduto" + Chr(13)
    SQL = SQL + PLstSel("W", ListaSetor, 2, "L", True, "Setor") + Chr(13)
    SQL = SQL + PLstSel("A", ListaGrupo, 5, "L", True, "Grupo") + Chr(13)
    SQL = SQL + " AND Codigo IN (SELECT Produto FROM LivEstMovimento WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                UNION" + Chr(13)
    SQL = SQL + "                SELECT Produto FROM EstGemsItem WHERE SUBSTR(Registro,1,2) = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                UNION" + Chr(13)
    SQL = SQL + "                SELECT Produto FROM LivEstInvItem WHERE SUBSTR(Registro,1,2) = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                )" + Chr(13)
    SQL = SQL + " ORDER BY NomeComplementar"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaProduto.AddItem (MLeftSt(TblCons("NomeComplementar"), 60) + " " + TblCons("Codigo") + " " + TblCons("Ean")) + Space(100) + TblCons("Codigo")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaProduto.ListIndex = 0
    ListaProduto.TopIndex = 0
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ChkTodosProduto_Click()
    ListaProduto.Visible = False
    If ChkTodosProduto.Value = 1 Then
        For ALoop = 0 To ListaProduto.ListCount - 1
            ListaProduto.Selected(ALoop) = True
        Next ALoop
    Else
        For ALoop = 0 To ListaProduto.ListCount - 1
            ListaProduto.Selected(ALoop) = False
        Next ALoop
    End If
    ListaProduto.ListIndex = -1
    ListaProduto.TopIndex = 0
    ListaProduto.Visible = True
End Sub
Private Sub CmdProduto_Click()
    CarregaProduto
    '****************************************************************************************************************************
    CmdAnalisar.Enabled = True
    '****************************************************************************************************************************
End Sub
Private Sub CmdAnalisar_Click()
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Gravar todos os Produtos Marcados" + Chr(13) + "           como Mix Fiscal para " + Chr(13) + "      as empresas selecionadas ???" + Chr(13) + Chr(13) + "              NÃO MARCADOS " + Chr(13) + "                    NAO SERÃO" + Chr(13) + "          INCLUIDOS/EXCLUIDOS", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbNo Then
        Me.Show: DoEvents
        Exit Sub
    End If
    Me.Show: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    For ALoop = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(ALoop) = True Then
            For BLoop = 0 To ListaProduto.ListCount - 1
                SQL = " DELETE LivEstMixFiscal" + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(Right(ListaProduto.List(BLoop), 7)) + Chr(13)
                SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(ALoop), 2))
                AbreTabela.SqlSELECT (SQL)
           Next BLoop
        End If
    Next ALoop
    '****************************************************************************************************************************
    If PLstCount(ListaProduto) <> 0 Then
        For ALoop = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.ListIndex = ALoop
            ListaEmpresa.TopIndex = ALoop
            If ListaEmpresa.Selected(ALoop) = True Then
               SQL = " INSERT INTO LivEstMixFiscal (Empresa,Codigo, MesAno)" + Chr(13)
               SQL = SQL + " SELECT " + MSqlStr(Left(ListaEmpresa.List(ALoop), 2)) + ",Codigo, " + MSqlStr("0000") + " FROM CadProduto" + Chr(13)
               SQL = SQL + PLstSel("W", ListaProduto, 7, "R", True, "Codigo") + Chr(13)
               SQL = SQL + " MINUS" + Chr(13)
               SQL = SQL + " SELECT Empresa, Codigo, " + MSqlStr("0000") + " FROM LivEstMixFiscal" + Chr(13)
               AbreTabela.SqlSELECT (SQL)
            End If
        Next ALoop
    End If
    '****************************************************************************************************************************
    ListaEmpresa.ListIndex = 0
    ListaEmpresa.TopIndex = 0
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    MsgBox "Ajustado com Sucesso"
    '****************************************************************************************************************************
    ListaProduto.Clear
    '****************************************************************************************************************************
    For ALoop = 0 To ListaGrupo.ListCount - 1
        ListaGrupo.Selected(ALoop) = False
    Next ALoop
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpOK_Click()
    If PLstCount(ListaEmpresa) = 0 Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    FraSelect.Visible = True
    DoEvents
    '****************************************************************************************************************************
    Arq = PastaLinner + "Video.txt"
    Open Arq For Output As #1
    '****************************************************************************************************************************
    SQL = " SELECT E.Codigo AS Empresa,E.Fantasia,P.NomeComplementar,P.Codigo,DECODE(P.Ean,'0000000000000',P.Ean13,P.Ean) AS Ean," + Chr(13)
    SQL = SQL + " P.Setor||'-'||S.Nome AS Setor,P.Grupo||'-'||G.Nome AS Grupo" + Chr(13)
    SQL = SQL + " FROM CadEmpresa E,CadProduto P,LivEstMixFiscal M,CadProdutoSetor S,CadProdutoGrupo G" + Chr(13)
    SQL = SQL + " WHERE M.Empresa = E.Codigo" + Chr(13)
    SQL = SQL + " AND   E.Codigo <> '00'" + Chr(13)
    SQL = SQL + " AND   M.Codigo = P.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Setor = S.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Grupo = G.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "M.Empresa") + Chr(13)
    SQL = SQL + " ORDER BY S.Nome,P.Setor,G.Nome,P.Grupo,P.NomeComplementar,E.Codigo"
    '************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + MLeftSt(TblCons("Setor"), 30)
            Ms = Ms + MLeftSt(TblCons("Grupo"), 30)
            Ms = Ms + TblCons("Empresa") + " " + MLeftSt(TblCons("Fantasia"), 15) + " " + MLeftSt(TblCons("NomeComplementar"), 55) + " " + TblCons("Codigo") + " "
            Ms = Ms + MLeftSt(TblCons("Ean"), 15)
            Print #1, Ms
            '************
            Termometro.Value = Termometro.Value + 1: DoEvents
            DoEvents
            '************
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "NotePad " + Arq, 1, 0
    Set Chamada = Nothing
    '****************************************************************************************************************************
    FraSelect.Visible = False
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdExcluir_Click()
    '****************************************************************************************************************************
    FraExcluir.Visible = True
    '****************************************************************************************************************************
    Class = 0
    '****************************************************************************************************************************
    ListaExcluir.Clear
    '****************************************************************************************************************************
    DisplayLetra
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub ChkTodosExcluir_Click()
    ListaExcluir.Visible = False
    If ChkTodosExcluir.Value = 1 Then
        For ALoop = 0 To ListaExcluir.ListCount - 1
            ListaExcluir.Selected(ALoop) = True
        Next ALoop
    Else
        For ALoop = 0 To ListaExcluir.ListCount - 1
            ListaExcluir.Selected(ALoop) = False
        Next ALoop
    End If
    ListaExcluir.ListIndex = -1
    ListaExcluir.TopIndex = 0
    ListaExcluir.Visible = True
End Sub
'********************************************************************************************************************************
Private Sub CmdExcluirGravar_Click()
    '****************************************************************************************************************************
    Me.Visible = False
    Msg = MsgBox("Excluir do Mix Todos Itens Marcados na Lista ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    If Msg = vbNo Then
        Me.Visible = True
        Exit Sub
    End If
    '****************************************************************************************************************************
    Msg = MsgBox("Excluir para Todas as Empresas ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    '****************************************************************************************************************************
    FraSelect.Visible = True
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DELETE LivEstMixFiscal " + Chr(13)
    SQL = SQL + PLstSel("W", ListaExcluir, 7, "R", True, "Codigo") + Chr(13)
    If Msg = vbNo Then
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    MsgBox "Excluido com Sucesso"
    '****************************************************************************************************************************
    FraSelect.Visible = False
    '****************************************************************************************************************************
    Me.Visible = True
    '****************************************************************************************************************************
    DisplayLetra
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdExcluirClasSetor_Click()
    '****************************************************************************************************************************
    Class = 1
    '****************************************************************************************************************************
    DisplayExcluir
    '****************************************************************************************************************************
End Sub
Private Sub CmdExcluirClasGrupo_Click()
    '****************************************************************************************************************************
    Class = 2
    '****************************************************************************************************************************
    DisplayExcluir
    '****************************************************************************************************************************
End Sub
Private Sub CmdExcluirClasProduto_Click()
    '****************************************************************************************************************************
    Class = 0
    '****************************************************************************************************************************
    DisplayExcluir
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub DisplayExcluir()
    '****************************************************************************************************************************
    ListaExcluir.Clear
    DoEvents
    '****************************************************************************************************************************
    Okk = False
    For A = 0 To ListaLetra.ListCount - 1
        If ListaLetra.Selected(A) = True Then GoTo 1000
    Next A
    '****************************************************************************************************************************
    MsgBox UCase("Selecione pelo menos uma Letra"), vbCritical, "Atenção   !!!"
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    FraSelect.Visible = True
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT * FROM (" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " P.Nome," + Chr(13)
    SQL = SQL + " P.Codigo," + Chr(13)
    SQL = SQL + " DECODE(P.Ean,'0000000000000',P.Ean13,P.Ean) AS Ean," + Chr(13)
    SQL = SQL + " P.Setor," + Chr(13)
    SQL = SQL + " S.Nome AS SetorNome," + Chr(13)
    SQL = SQL + " P.Grupo," + Chr(13)
    SQL = SQL + " G.Nome AS GrupoNome" + Chr(13)
    SQL = SQL + " FROM CadProduto P," + Chr(13)
    SQL = SQL + "      CadProdutoSetor S," + Chr(13)
    SQL = SQL + "      CadProdutoGrupo G" + Chr(13)
    SQL = SQL + " WHERE P.Setor = S.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Grupo = G.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Codigo IN (SELECT Codigo FROM LivEstMixFiscal WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + PLstSel("A", ListaLetra, 1, "L", True, "SUBSTR(NVL(P.Nome,' '),1,1)") + Chr(13)
    If Class = 0 Then SQL = SQL + " ORDER BY P.Nome" + Chr(13)
    If Class = 1 Then SQL = SQL + " ORDER BY S.Nome,P.Nome" + Chr(13)
    If Class = 2 Then SQL = SQL + " ORDER BY G.Nome,P.Nome" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + " WHERE ROWNUM <=32000" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaExcluir.AddItem (MLeftSt(TblCons("Nome"), 50) + " " + TblCons("Codigo") + " " + MLeftSt(TblCons("Ean"), 14)) + " " + MLeftSt(TblCons("Setor") + "-" + TblCons("SetorNome"), 30) + " " + MLeftSt(TblCons("Grupo") + "-" + TblCons("GrupoNome"), 30) + Space(100) + TblCons("Codigo")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    FraSelect.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub DisplayLetra()
    '****************************************************************************************************************************
    ChkTodosExcluir.Value = 0
    '****************************************************************************************************************************
    ListaExcluir.Clear
    '****************************************************************************************************************************
    ListaLetra.Clear
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT SUBSTR(NVL(TRIM(P.Nome),'#'),1,1) AS Letra,COUNT(*) AS Item" + Chr(13)
    SQL = SQL + " FROM CadProduto P" + Chr(13)
    SQL = SQL + " WHERE P.Codigo IN (SELECT Codigo FROM LivEstMixFiscal WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + " GROUP BY SUBSTR(NVL(TRIM(P.Nome),'#'),1,1)" + Chr(13)
    SQL = SQL + " ORDER BY SUBSTR(NVL(TRIM(P.Nome),'#'),1,1)" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaLetra.AddItem (MLeftSt(TblCons("Letra"), 5) + " ITEMS : " + PFormat(TblCons("Item"), "99999#"))
            TblCons.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdExcluirSair_Click()
    ListaExcluir.Clear
    '****************************************************************************************************************************
    FraExcluir.Visible = False
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
'********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
