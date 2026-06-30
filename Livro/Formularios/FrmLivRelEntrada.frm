VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelEntrada 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Registro de Entradas"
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
   Icon            =   "FrmLivRelEntrada.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin VB.Frame FraAguarde 
      Height          =   6375
      Left            =   10500
      TabIndex        =   23
      Top             =   5760
      Width           =   11475
      Begin VB.Label LblAguarde 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "AGUARDE ..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   48
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   1110
         Left            =   2610
         TabIndex        =   24
         Top             =   2310
         Width           =   5955
      End
   End
   Begin VB.CheckBox ChkSomarIcmsRetido 
      Caption         =   "Somar no IcmsRetido"
      ForeColor       =   &H00C000C0&
      Height          =   210
      Left            =   6100
      TabIndex        =   21
      Top             =   3950
      Visible         =   0   'False
      Width           =   2865
   End
   Begin VB.CheckBox ChkSomaSt 
      Caption         =   "Somar Valor ST no Campo 3.Operações sem crédito do imposto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C000C0&
      Height          =   465
      Left            =   6100
      TabIndex        =   20
      Top             =   3510
      Width           =   2835
   End
   Begin VB.CommandButton CmdAtualizar 
      Caption         =   "&Filtrar CFOP"
      Height          =   885
      Left            =   9180
      Picture         =   "FrmLivRelEntrada.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3360
      Width           =   1905
   End
   Begin VB.CheckBox ChkCfopTodos 
      Caption         =   "Check1"
      Height          =   210
      Left            =   6150
      TabIndex        =   2
      Top             =   270
      Width           =   195
   End
   Begin VB.CheckBox ChkEmpresaTodos 
      Caption         =   "Check1"
      Height          =   210
      Left            =   5820
      TabIndex        =   22
      Top             =   270
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.CheckBox ChkObs 
      Caption         =   "Trazer a Observação da Gems"
      Height          =   210
      Left            =   6100
      TabIndex        =   19
      Top             =   3330
      Width           =   2865
   End
   Begin VB.ListBox ListaEmpresa 
      BackColor       =   &H80000018&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2790
      Left            =   5760
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   15
      Top             =   480
      Visible         =   0   'False
      Width           =   300
   End
   Begin VB.ListBox ListaCfop 
      BackColor       =   &H80000018&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2790
      Left            =   6105
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   495
      Width           =   4965
   End
   Begin Threed.SSFrame SSFrame1 
      Height          =   2100
      Left            =   6100
      TabIndex        =   4
      Top             =   4250
      Width           =   4965
      _Version        =   65536
      _ExtentX        =   8758
      _ExtentY        =   3704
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
      Alignment       =   1
      Font3D          =   400
      ShadowStyle     =   16964
      MousePointer    =   1
      Enabled         =   -1  'True
      Begin VB.TextBox TxtLivro 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   3240
         MaxLength       =   5
         TabIndex        =   12
         Top             =   600
         Width           =   825
      End
      Begin VB.TextBox TxtUltPagina 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1950
         MaxLength       =   10
         TabIndex        =   10
         Top             =   600
         Width           =   660
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   150
         Top             =   1050
         Visible         =   0   'False
         Width           =   4650
         _ExtentX        =   8202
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
         Picture         =   "FrmLivRelEntrada.frx":0894
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin VB.TextBox TxtDatMin 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1410
         MaxLength       =   10
         TabIndex        =   6
         Top             =   200
         Width           =   1200
      End
      Begin VB.TextBox TxtDatMax 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2850
         MaxLength       =   10
         TabIndex        =   8
         Top             =   200
         Width           =   1200
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   400
         Left            =   120
         TabIndex        =   13
         Top             =   1530
         Width           =   1860
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   400
         Left            =   3120
         TabIndex        =   14
         Top             =   1500
         Width           =   1740
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2310
         Top             =   1500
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
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Livro :"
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
         Left            =   2670
         TabIndex        =   11
         Top             =   600
         Width           =   510
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Próxima Pagina :"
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
         Left            =   510
         TabIndex        =   9
         Top             =   600
         Width           =   1350
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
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
         Left            =   510
         TabIndex        =   5
         Top             =   200
         Width           =   435
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "A"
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
         Left            =   2670
         TabIndex        =   7
         Top             =   200
         Width           =   120
      End
   End
   Begin Threed.SSFrame FraRelatorio 
      Height          =   6165
      Left            =   45
      TabIndex        =   17
      ToolTipText     =   "Duplo click para trocar nomes"
      Top             =   150
      Width           =   5595
      _Version        =   65536
      _ExtentX        =   9869
      _ExtentY        =   10874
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
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5460
         Left            =   100
         Sorted          =   -1  'True
         TabIndex        =   18
         Top             =   360
         Width           =   5385
      End
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "EMPRESAS"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   5760
      TabIndex        =   16
      Top             =   255
      Visible         =   0   'False
      Width           =   300
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "CFOPs"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   6100
      TabIndex        =   0
      Top             =   255
      Width           =   5000
   End
End
Attribute VB_Name = "FrmLivRelEntrada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Selecionando As Boolean
Dim Carregando As Boolean
Private Sub Form_Load()
    '******************************************************************************************************************
    '******************************************************************************************************************
    '******************************************************************************************************************
    ServerOk = "OK"
    '******************************************************************************************************************
    '******************************************************************************************************************
    '******************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    Relatorios
    '******************************************************************************************************************
    FraAguarde.Top = 0
    FraAguarde.Left = 0
    '******************************************************************************************************************
    Me.Show: DoEvents
    '******************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    TxtDatMin = MascRet
    '******************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    TxtDatMax.SetFocus
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    ListaEmpresa.Clear
    '******************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.Selected(A) = True
           Exit For
        End If
    Next A
    '******************************************************************************************************************
    Screen.MousePointer = 0
    '******************************************************************************************************************
    TxtUltPagina = "2"
    TxtLivro = "1"
    '******************************************************************************************************************
    Arq = CaminhoRelatorio + "LivEntradaSomaSt.Txt"
    If ArquivExiste(Arq) = False Then
        Open Arq For Output As #1
        Print #1, CStr(0)
        Close #1
    Else
        Open Arq For Input As #1
        Line Input #1, WW
        Close #1
        ChkSomaSt.Value = MVal(WW)
    End If
    '******************************************************************************************************************
    CarregaCfop
    '******************************************************************************************************************
    CmdAtualizar.Enabled = True
    '******************************************************************************************************************
    ListaCfop.SetFocus
    '******************************************************************************************************************
End Sub
Private Sub ChkSomaSt_Click()
    Arq = CaminhoRelatorio + "LivEntradaSomaSt.Txt"
    Open Arq For Output As #1
    Print #1, CStr(ChkSomaSt.Value)
    Close #1
    If ChkSomaSt.Value = 1 Then
       ChkSomarIcmsRetido.Visible = True
    Else
       ChkSomarIcmsRetido.Visible = False
    End If
End Sub
Private Sub ListaCfop_GotFocus()
    Carregando = False
End Sub
Private Sub CarregaCfop()
    '******************************************************************************************************************
    If TxtDatMin = "" Or TxtDatMax = "" Then Exit Sub
    '******************************************************************************************************************
    FraAguarde.Visible = True: DoEvents
    '******************************************************************************************************************
    Screen.MousePointer = vbHourglass
    DoEvents
    '******************************************************************************************************************
    ChkCfopTodos.Value = 0
    '******************************************************************************************************************
    TxtUltPagina.SetFocus: DoEvents
    '******************************************************************************************************************
    Carregando = True
    '******************************************************************************************************************
    ListaCfop.Clear
    '******************************************************************************************************************
    If PLstCount(ListaEmpresa) <> 0 Then
        SQL = " SELECT Codigo,Nome" + Chr(13)
        SQL = SQL + " FROM LivCfop" + Chr(13)
        SQL = SQL + " WHERE Codigo IN (SELECT F.Cfop" + Chr(13)
        SQL = SQL + "                  FROM   EstGems G, EstGemsFiscais F,CadTipoMovimento T" + Chr(13)
        SQL = SQL + "                  WHERE  G.Registro = F.Registro" + Chr(13)
        SQL = SQL + "                  AND    F.TipoMovimento = T.Codigo" + Chr(13)
        SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
        SQL = SQL + "                  AND    G.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
        SQL = SQL + "                  AND    G.TipoGems IN('1','2')" + Chr(13)
        SQL = SQL + "                  AND    G.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X' )" + Chr(13)
        SQL = SQL + "                  AND    G.Cfop <> " + MSqlStr("9999") + Chr(13)
        SQL = SQL + "                  AND    F.Cfop < " + MSqlStr("5000") + Chr(13)
        SQL = SQL + "                  AND    T.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
        SQL = SQL + "                  AND    T.LivrosIcms =" + MSqlStr("X") + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                ListaCfop.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
                TblCons.MoveNext
            Wend
            ListaCfop.SetFocus
        Else
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não existe movimentação para este período ...", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtDatMin.SetFocus
        End If
        Set TblCons = Nothing
    End If
    '******************************************************************************************************************
    Screen.MousePointer = 0
    '******************************************************************************************************************
    FraAguarde.Visible = False
    '******************************************************************************************************************
End Sub
Private Sub ChkEmpresaTodos_Click()
    Selecionando = True
    If ChkEmpresaTodos.Value = 1 Then
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaEmpresa.ListCount - 1
           ListaEmpresa.Selected(A) = False
       Next A
    End If
    Selecionando = False
    ListaEmpresa.ListIndex = -1
    ListaEmpresa.TopIndex = 0
    DoEvents
    If Carregando = False Then ListaCfop.Clear
    CmdAtualizar.Enabled = True
End Sub
Private Sub ChkCfopTodos_Click()
    If ChkCfopTodos.Value = 1 Then
       For A = 0 To ListaCfop.ListCount - 1
           ListaCfop.Selected(A) = True
       Next A
    Else
       For A = 0 To ListaCfop.ListCount - 1
           ListaCfop.Selected(A) = False
       Next A
    End If
    ListaCfop.ListIndex = -1
    ListaCfop.TopIndex = 0
End Sub
Private Sub ListaEmpresa_Click()
    If Selecionando = True Then Exit Sub
    If Carregando = False Then ListaCfop.Clear
    CmdAtualizar.Enabled = True
    TxtDatMin.SetFocus
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    '****************************************************************************************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, MLeftSt("Titulo", 40) + "NomedoRpt"
    Print #1, MLeftSt("Registro de Entrada", 40) + "LivEntrada.rpt"
    Print #1, MLeftSt("Registro de Entrada-(Alf/Dat/Num)", 40) + "LivEntradaAlf.rpt"
    Print #1, MLeftSt("Registro de Entrada-Cst (Dt/Num)", 40) + "LivEntradaCst.rpt"
    Print #1, MLeftSt("Registro de Entrada-Cst (Dt/Alf)", 40) + "LivEntradaCstAlf.rpt"
    Print #1, MLeftSt("Registro de Entrada-Dat/Doc/Forn", 40) + "LivEntradaCI.rpt"
    Print #1, MLeftSt("Registro de Entrada-Data-St Outras", 40) + "LivEntradaCDST.rpt"
    Print #1, MLeftSt("Registro de Entrada-Difal", 40) + "LivEntradaDifal.rpt"
    Print #1, MLeftSt("Registro de Entrada-Ipi", 40) + "LivEntrada_Ipi.rpt"
    Close #1
    '****************************************************************************************************************************
    'Data                                    LivEntradaCD
    'Data-St Outras                          LivEntradaCDST
    'Entrada-Dat/Forn/Doc                    LivEntradaCIDat
    'Entrada-Doc/Dat/Forn                    LivEntradaCIDoc
    'Margem                                  LivEntradaCM
    'Mod II                                  LivEntradaC
    'ObsFiscal                               LivEntradaCObs
    'Padrão                                  LivEntradaCFM
    'Padrão-500 Pag                          LivEntradaCFM500
    'Padrão-Data-500 Pag                     LivEntradaCD500
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If InStr(Rpt, UCase("LivEntrada?")) <> 0 Or (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
'********************************************************************************************************************************
Private Sub CmdAtualizar_Click()
    CarregaCfop
End Sub
'********************************************************************************************************************************
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo + "         " + ListaRelatorio.List(ListaRelatorio.ListIndex)
End Sub
'*********************************************************************************************************************************
Private Sub CmdImpOK_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório...", vbExclamation, "Atenção !!!"
        If Desenvolvimento = False Then
            ListaRelatorio.SetFocus
            Exit Sub
        End If
    End If
    '*****************************************************************************************************************************
    If PLstCount(ListaCfop) = 0 Then
        MsgBox "Selecione pelo menos um Cfop...", vbExclamation, "Atenção !!!"
        If CmdAtualizar.Enabled = True Then
            ListaCfop.SetFocus
        Else
            CmdAtualizar.Enabled = True
            CmdAtualizar.SetFocus
        End If
        Exit Sub
    End If
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: DatMin = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: DatMax = MascRetSql
    '*****************************************************************************************************************************
    SQL = "SELECT RegApur FROM LivCadEmpresa Where Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    RegimeApuracao = TblCadEmpresa("RegApur")                                                                                                         '0-Simples   1-Presumido  2-Lucro Real
    Set TblCadEmpresa = Nothing
    '*****************************************************************************************************************************
    Carregado = False
    '*****************************************************************************************************************************
    SQL = "DELETE LivEntradaTmp"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DELETE LivEntrada"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + "("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128),"
    SQL = SQL + " UltPagina  NUMBER(5),"
    SQL = SQL + " LIVRO  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(A) = True Then
            '*********************************************************************************************************************
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
            SQL = SQL + "(EMPRESA,PERIODO,UltPagina,LIVRO)"
            SQL = SQL + " VALUES("
            SQL = SQL + MSqlStr(Left(ListaEmpresa.List(A), 2)) + ","
            SQL = SQL + MSqlStr(" PERÍODO:" + TxtDatMin + " A " + TxtDatMax) + ","
            SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ","
            SQL = SQL + MSqlStr(Val(TxtLivro)) + ")"
            AbreTabela.SqlSELECT (SQL)
            '*********************************************************************************************************************
        End If
    Next A
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_EstGemsFiscaisRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_EstGemsFiscaisRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM EstGemsFiscais WHERE 1 = 2"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "  DELETE " + "T" + UsuarioCodigo + "_EstGemsFiscaisRel" + Chr(13)
    SQL = SQL + "  WHERE Registro IN(" + Chr(13)
    SQL = SQL + "                    SELECT Registro" + Chr(13)
    SQL = SQL + "                    FROM   EstGems" + Chr(13)
    SQL = SQL + "                    WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND    Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    '********************************************* ELIMINANDO VIEW FISCAIS *******************************************************
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_EstGemsFiscaisRel (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Aliquota," + Chr(13)
        SQL = SQL + " AliquotaSimples," + Chr(13)
        SQL = SQL + " IcmsBase," + Chr(13)
        SQL = SQL + " IcmsBaseSimples," + Chr(13)
        SQL = SQL + " IcmsSt," + Chr(13)
        SQL = SQL + " IcmsIsento," + Chr(13)
        SQL = SQL + " IcmsOutras," + Chr(13)
        SQL = SQL + " Cst," + Chr(13)
        SQL = SQL + " ReducaoIcms," + Chr(13)
        SQL = SQL + " IpiBase," + Chr(13)
        SQL = SQL + " IpiIsento," + Chr(13)
        SQL = SQL + " IpiOutras," + Chr(13)
        SQL = SQL + " IpiCredito," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Cfop," + Chr(13)
        SQL = SQL + " Decreto," + Chr(13)
        SQL = SQL + " IpiImposto," + Chr(13)
        SQL = SQL + " IcmsImposto," + Chr(13)
        SQL = SQL + " IcmsImpostoSimples," + Chr(13)
        SQL = SQL + " PisBase," + Chr(13)
        SQL = SQL + " Pis," + Chr(13)
        SQL = SQL + " CofinsBase," + Chr(13)
        SQL = SQL + " Cofins," + Chr(13)
        SQL = SQL + " ValorIcmsDifal," + Chr(13)
        SQL = SQL + " AliqSaida," + Chr(13)
        SQL = SQL + " AliqEntrada," + Chr(13)
        SQL = SQL + " SegFrete)" + Chr(13)
        SQL = SQL + " SELECT I.Registro                                                      AS Registro," + Chr(13)
        If RegimeApuracao <> "0" Then
            SQL = SQL + "               CASE WHEN NVL(SUM(I.Fecp),0) = 0" + Chr(13)
            SQL = SQL + "                    THEN I.Icms" + Chr(13)
            SQL = SQL + "                    ELSE I.Icms + 2" + Chr(13)
            SQL = SQL + "               END                                                  AS Aliquota," + Chr(13)
            SQL = SQL + "         0                                                          AS AliquotaSimples," + Chr(13)
            SQL = SQL + "         SUM(I.BaseIcms)                                            AS IcmsBase," + Chr(13)
            SQL = SQL + "         SUM(I.BaseIcms_Simples)                                    AS IcmsBaseSimples," + Chr(13)
            SQL = SQL + "         SUM(NVL(I.ValorIcmsSt,0) +  NVL(I.FecpSt,0))               AS IcmsSt," + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                   FROM LivSTributaria" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                              WHERE Tipo = 'IS'" + Chr(13)
            Else
                SQL = SQL + "                              WHERE TipoSimples = 'IS'" + Chr(13)
            End If
            SQL = SQL + "                                )" + Chr(13)
            SQL = SQL + "                     )" + Chr(13)
            SQL = SQL + "              ), 0)" + Chr(13)
            SQL = SQL + "         +" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi-Vi.BaseIcms - NVL(Vi.DespAcesNT,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND NVL(Vi.Reducao, 0)<>0" + Chr(13)
            SQL = SQL + "                 AND Vi.BaseIcms > 0" + Chr(13)
            SQL = SQL + "            ), 0)" + Chr(13)
            SQL = SQL + "         -" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND Substr(Vi.Cst,2) in ('20', '70')" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "                 AND (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "            ), 0)" + Chr(13)
            SQL = SQL + "         -" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = VI.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20', '70')" + Chr(13)
            SQL = SQL + "            ), 0)                                                                     AS IcmsIsento," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) + NVL(Vi.DespAcesNT,0) + NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGems Vg," + Chr(13)
            SQL = SQL + "                     EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vg.Registro = Vi.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND (Vi.BaseIcms = 0 AND Vi.Baseicms_Simples = 0)" + Chr(13)
            SQL = SQL + "                AND ((G.SituacaoDocFiscal NOT IN ('06', '07')) OR (G.SituacaoDocFiscal = '06' AND G.VALORCONTABIL > 0))" + Chr(13)
            SQL = SQL + "                AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                  FROM LivSTributaria" + Chr(13)
            SQL = SQL + "                                 WHERE Codigo <> '500'" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                               AND Tipo IN ('OU','ST')" + Chr(13)
            Else
                SQL = SQL + "                               AND TipoSimples IN ('OU','ST')" + Chr(13)
            End If
            SQL = SQL + "                               )" + Chr(13)
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + "              AND    SUBSTR(VI.Cst,2,2) NOT IN ('10','70')" + Chr(13)
            SQL = SQL + "            ),0)       " + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(NVL(Vi.RegimeArtigo6Epta,0))" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "            ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.DespAcesNT)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND (NVL(Vi.Reducao, 0) <> 0 AND Vi.BaseIcms > 0 OR SUBSTR(VI.Cst,2) NOT IN ('10','70'))" + Chr(13)
            SQL = SQL + "            ),0)" + Chr(13)
            SQL = SQL + "         +" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total - Vi.BaseIcms - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND Substr(Vi.Cst,2) IN ('10','70')" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = 0" + Chr(13)
            SQL = SQL + "                 AND ((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) > 0 OR NVL(Vi.ValorStNaoDestacado,0) > 0)" + Chr(13)
            SQL = SQL + "             ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.Total,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst,2) = '60'" + Chr(13)
            SQL = SQL + "                 AND (Vi.ValorIcmsSt + Vi.ValorStNaoDestacado) = 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.Segfrete,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop,2) IN ('202','411')" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Nvl(VI.Total, 0) - (Nvl(VI.BaseIcms,0)))" + Chr(13)
            SQL = SQL + "               FROM EstgemsItem VI" + Chr(13)
            SQL = SQL + "              WHERE VI.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND VI.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND VI.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                AND VI.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND SUBSTR(VI.Cst, 2) = '00'" + Chr(13)
            SQL = SQL + "                AND VI.Desconto = 0" + Chr(13)
            SQL = SQL + "                AND VI.DespAcesNT = 0" + Chr(13)
            SQL = SQL + "                AND VI.ValorIcmsDiferido = 0" + Chr(13)
            SQL = SQL + "                AND SUBSTR(VI.Cfop, 2) = '202'" + Chr(13)
            SQL = SQL + "             ),0)" + Chr(13)
            SQL = SQL + "                                                                    AS IcmsOutras," + Chr(13)
            SQL = SQL + "        I.Cst                                                       AS Cst," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - Vi.Ipi - Vi.BaseIcms)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND NVL(Vi.Reducao, 0) <> 0" + Chr(13)
            SQL = SQL + "                AND Vi.BaseIcms > 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        -" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "              FROM  EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst IN ('020','051')" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "              AND   Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "              AND   (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        -" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = Vi.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(SUM(I.Fecp),0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20','51', '70')" + Chr(13)
            SQL = SQL + "              ), 0)                                                 AS ReducaoIcms," + Chr(13)
        Else
            SQL = SQL + "       0 AS Aliquota," + Chr(13)
            SQL = SQL + "       0 AS AliquotaSimples," + Chr(13)
            SQL = SQL + "       0 AS IcmsBase," + Chr(13)
            SQL = SQL + "       0 AS IcmsBaseSimples," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0))) FROM EstGemsItem Vi WHERE Vi.Registro = I.Registro),0) AS IcmsSt," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT) FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples = 'IS'),0) AS IcmsIsento," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT +  NVL(Vi.RegimeArtigo6Epta,0)) FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples IN('OU','ST')),0) AS IcmsOutras," + Chr(13)
            SQL = SQL + "       I.Cst," + Chr(13)
            SQL = SQL + "       0                                                        AS ReducaoIcms," + Chr(13)
        End If
        SQL = SQL + "        0                                                           AS IpiBase," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiIsento," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiOutras," + Chr(13)
        SQL = SQL + "        SUM(NVL(I.Ipi,0))                                           AS IpiCredito," + Chr(13)
        SQL = SQL + "        G.TipoMovimento                                             AS TipoMovimento," + Chr(13)
        SQL = SQL + "        I.Cfop                                                      AS Cfop," + Chr(13)
        SQL = SQL + "        '0000'                                                      AS Decreto," + Chr(13)
        SQL = SQL + "        SUM(NVL(I.Ipi,0))                                           AS IpiImposto," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms + NVL(I.Fecp,0))                            AS IcmsImposto," + Chr(13)
        SQL = SQL + "        SUM(NVL(I.ValorIcms_Simples,0))                             AS IcmsImpostoSimples," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase)                                              AS PisBase," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)                                                  AS Pis," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)                                           AS CofinsBase," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)                                               AS Cofins," + Chr(13)
        SQL = SQL + "        SUM(NVL(I.ValorIcmsDifal,0))                                AS ValorIcmsDifal," + Chr(13)
        SQL = SQL + "        MAX(NVL(I.AliqSaida,0))                                     AS AliqSaida," + Chr(13)
        SQL = SQL + "        MAX(NVL(I.AliqEntrada,0))                                   AS AliqEntrada," + Chr(13)
        SQL = SQL + "        SUM(DECODE(NVL(I.Icms_Simples,0),0,0,NVL(I.SegFrete,0)))    AS SegFrete" + Chr(13)
        SQL = SQL + " FROM   EstGems G," + Chr(13)
        SQL = SQL + "        EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
        '*************************************************************************************************************************
        '***************************************** SOMENTE ESTA PARTE SERÁ DIFERENTE *********************************************
        '*************************************************************************************************************************
        SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
        '*************************************************************************************************************************
       'SQL = SQL + " AND    G.Registro = '0200000000026314'" + Chr(13) '                                                                             'QuickACEss
        '*************************************************************************************************************************
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + "          I.Registro," + Chr(13)
        SQL = SQL + "          I.Icms," + Chr(13)
        SQL = SQL + "          G.TipoMovimento," + Chr(13)
        SQL = SQL + "          I.Cfop," + Chr(13)
        SQL = SQL + "          I.Cst," + Chr(13)
        SQL = SQL + "          I.Reducao," + Chr(13)
        SQL = SQL + "          G.ValorContabil," + Chr(13)
        SQL = SQL + "          G.SituacaoDocFiscal" + Chr(13)
    Else
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_EstGemsFiscaisRel (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Aliquota," + Chr(13)
        SQL = SQL + " AliquotaSimples," + Chr(13)
        SQL = SQL + " IcmsBase," + Chr(13)
        SQL = SQL + " IcmsBaseSimples," + Chr(13)
        SQL = SQL + " IcmsSt," + Chr(13)
        SQL = SQL + " IcmsIsento," + Chr(13)
        SQL = SQL + " IcmsOutras," + Chr(13)
        SQL = SQL + " Cst," + Chr(13)
        SQL = SQL + " ReducaoIcms," + Chr(13)
        SQL = SQL + " IpiBase," + Chr(13)
        SQL = SQL + " IpiIsento," + Chr(13)
        SQL = SQL + " IpiOutras," + Chr(13)
        SQL = SQL + " IpiCredito," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Cfop," + Chr(13)
        SQL = SQL + " Decreto," + Chr(13)
        SQL = SQL + " IpiImposto," + Chr(13)
        SQL = SQL + " IcmsImposto," + Chr(13)
        SQL = SQL + " IcmsImpostoSimples," + Chr(13)
        SQL = SQL + " PisBase," + Chr(13)
        SQL = SQL + " Pis," + Chr(13)
        SQL = SQL + " CofinsBase," + Chr(13)
        SQL = SQL + " Cofins," + Chr(13)
        SQL = SQL + " ValorIcmsDifal," + Chr(13)
        SQL = SQL + " AliqSaida," + Chr(13)
        SQL = SQL + " AliqEntrada," + Chr(13)
        SQL = SQL + " SegFrete)" + Chr(13)
        SQL = SQL + " SELECT I.Registro                                                      AS Registro," + Chr(13)
        If RegimeApuracao <> "0" Then
            SQL = SQL + "               CASE WHEN NVL(I.Fecp,0) = 0" + Chr(13)
            SQL = SQL + "                    THEN I.Icms" + Chr(13)
            SQL = SQL + "                    ELSE I.Icms + 2" + Chr(13)
            SQL = SQL + "               END                                                  AS Aliquota," + Chr(13)
            SQL = SQL + "         0                                                          AS AliquotaSimples," + Chr(13)
            SQL = SQL + "         SUM(I.BaseIcms)                                            AS IcmsBase," + Chr(13)
            SQL = SQL + "         SUM(I.BaseIcms_Simples)                                    AS IcmsBaseSimples," + Chr(13)
            SQL = SQL + "         SUM(NVL(I.ValorIcmsSt,0) +  NVL(I.FecpSt,0))               AS IcmsSt," + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                   FROM LivSTributaria" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                              WHERE Tipo = 'IS'" + Chr(13)
            Else
                SQL = SQL + "                              WHERE TipoSimples = 'IS'" + Chr(13)
            End If
            SQL = SQL + "                                )" + Chr(13)
            SQL = SQL + "                     )" + Chr(13)
            SQL = SQL + "              ), 0)" + Chr(13)
            SQL = SQL + "         +" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total-Vi.Ipi-Vi.BaseIcms - NVL(Vi.DespAcesNT,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND NVL(Vi.Reducao, 0)<>0" + Chr(13)
            SQL = SQL + "                 AND Vi.BaseIcms > 0" + Chr(13)
            SQL = SQL + "            ), 0)" + Chr(13)
            SQL = SQL + "         -" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "                 AND Substr(Vi.Cst,2) in ('20', '70')" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "                 AND (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "            ), 0)" + Chr(13)
            SQL = SQL + "         -" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = VI.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20', '70')" + Chr(13)
            SQL = SQL + "            ), 0)                                                                     AS IcmsIsento," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) + NVL(Vi.DespAcesNT,0) + NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGems Vg," + Chr(13)
            SQL = SQL + "                     EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND Vg.Registro = Vi.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND (Vi.BaseIcms = 0 AND Vi.Baseicms_Simples = 0)" + Chr(13)
            SQL = SQL + "                AND ((G.SituacaoDocFiscal NOT IN ('06', '07')) OR (G.SituacaoDocFiscal = '06' AND G.VALORCONTABIL > 0))" + Chr(13)
            SQL = SQL + "                AND (Vi.Cst IN (SELECT Codigo" + Chr(13)
            SQL = SQL + "                                  FROM LivSTributaria" + Chr(13)
            SQL = SQL + "                                 WHERE Codigo <> '500'" + Chr(13)
            If RegimeApuracao <> 0 Then
                SQL = SQL + "                               AND Tipo IN ('OU','ST')" + Chr(13)
            Else
                SQL = SQL + "                               AND TipoSimples IN ('OU','ST')" + Chr(13)
            End If
            SQL = SQL + "                               )" + Chr(13)
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + "              AND    SUBSTR(VI.Cst,2,2) NOT IN ('10','70')" + Chr(13)
            SQL = SQL + "            ),0)       " + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(NVL(Vi.RegimeArtigo6Epta,0))" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "            ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.DespAcesNT)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND (NVL(Vi.Reducao, 0) <> 0 AND Vi.BaseIcms > 0 OR SUBSTR(VI.Cst,2) NOT IN ('10','70'))" + Chr(13)
            SQL = SQL + "            ),0)" + Chr(13)
            SQL = SQL + "         +" + Chr(13)
            SQL = SQL + "         NVL((SELECT SUM(Vi.Total - Vi.BaseIcms - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi)" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND Substr(Vi.Cst,2) IN ('10','70')" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = 0" + Chr(13)
            SQL = SQL + "                 AND ((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) > 0 OR NVL(Vi.ValorStNaoDestacado,0) > 0)" + Chr(13)
            SQL = SQL + "             ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.Total,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst,2) = '60'" + Chr(13)
            SQL = SQL + "                 AND (Vi.ValorIcmsSt + Vi.ValorStNaoDestacado) = 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((" + Chr(13)
            SQL = SQL + "              SELECT SUM(Nvl(Vi.Segfrete,0))" + Chr(13)
            SQL = SQL + "                FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop,2) IN ('202','411')" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        +" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Nvl(VI.Total, 0) - (Nvl(VI.BaseIcms,0)))" + Chr(13)
            SQL = SQL + "               FROM EstgemsItem VI" + Chr(13)
            SQL = SQL + "              WHERE VI.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND VI.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND VI.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                AND VI.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND G.SituacaoDocFiscal NOT IN ('06', '07')" + Chr(13)
            SQL = SQL + "                AND SUBSTR(VI.Cst, 2) = '00'" + Chr(13)
            SQL = SQL + "                AND VI.Desconto = 0" + Chr(13)
            SQL = SQL + "                AND VI.DespAcesNT = 0" + Chr(13)
            SQL = SQL + "                AND VI.ValorIcmsDiferido = 0" + Chr(13)
            SQL = SQL + "                AND SUBSTR(VI.Cfop, 2) = '202'" + Chr(13)
            SQL = SQL + "             ),0)" + Chr(13)
            SQL = SQL + "                                                                    AS IcmsOutras," + Chr(13)
            SQL = SQL + "        I.Cst                                                       AS Cst," + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Vi.Total - Vi.Ipi - Vi.BaseIcms)" + Chr(13)
            SQL = SQL + "               FROM EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                AND Vi.Cst  = I.Cst" + Chr(13)
            SQL = SQL + "                AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                AND NVL(Vi.Reducao, 0) <> 0" + Chr(13)
            SQL = SQL + "                AND Vi.BaseIcms > 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        -" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)))" + Chr(13)
            SQL = SQL + "              FROM  EstGemsItem Vi" + Chr(13)
            SQL = SQL + "              WHERE Vi.Registro =  I.Registro" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst IN ('020','051')" + Chr(13)
            SQL = SQL + "              AND   Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "              AND   Vi.Reducao <> 0" + Chr(13)
            SQL = SQL + "              AND   (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) <> 0" + Chr(13)
            SQL = SQL + "              ),0)" + Chr(13)
            SQL = SQL + "        -" + Chr(13)
            SQL = SQL + "        NVL((SELECT SUM(Nvl(Vi.DespAces, 0))" + Chr(13)
            SQL = SQL + "                FROM EstGems GG, EstGemsItem Vi" + Chr(13)
            SQL = SQL + "               WHERE GG.Registro = Vi.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Registro = I.Registro" + Chr(13)
            SQL = SQL + "                 AND Vi.Cfop = I.Cfop" + Chr(13)
            SQL = SQL + "                 AND CASE WHEN NVL(VI.Fecp,0) = 0 THEN VI.Icms ELSE VI.Icms + 2 END = CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END" + Chr(13)
            SQL = SQL + "                 AND Vi.Cst = I.Cst" + Chr(13)
            SQL = SQL + "                 AND Vi.Reducao = I.Reducao" + Chr(13)
            SQL = SQL + "                 AND GG.ProprioTerceiros = 'P'" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cfop, 2, 3) IN ('202', '411')" + Chr(13)
            SQL = SQL + "                 AND SUBSTR(Vi.Cst, 2, 2) IN ('20','51', '70')" + Chr(13)
            SQL = SQL + "              ), 0)                                                 AS ReducaoIcms," + Chr(13)
        Else
            SQL = SQL + "       0 AS Aliquota," + Chr(13)
            SQL = SQL + "       0 AS AliquotaSimples," + Chr(13)
            SQL = SQL + "       0 AS IcmsBase," + Chr(13)
            SQL = SQL + "       0 AS IcmsBaseSimples," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM((NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0))) FROM EstGemsItem Vi WHERE Vi.Registro = I.Registro),0) AS IcmsSt," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT) FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples = 'IS'),0) AS IcmsIsento," + Chr(13)
            SQL = SQL + "       NVL((SELECT SUM(Vi.Total - (NVL(Vi.ValorIcmsSt,0) +  NVL(Vi.FecpSt,0)) - Vi.Ipi + Vi.DespAcesNT +  NVL(Vi.RegimeArtigo6Epta,0)) FROM EstGemsItem Vi,LivStributaria S WHERE Vi.Registro = I.Registro AND Vi.Cfop = I.Cfop AND Vi.Cst = I.Cst AND Vi.Reducao = I.Reducao AND Vi.Cst = S.Codigo AND S.TipoSimples IN('OU','ST')),0) AS IcmsOutras," + Chr(13)
            SQL = SQL + "       I.Cst," + Chr(13)
            SQL = SQL + "       0                                                        AS ReducaoIcms," + Chr(13)
        End If
        SQL = SQL + "        0                                                           AS IpiBase," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiIsento," + Chr(13)
        SQL = SQL + "        0                                                           AS IpiOutras," + Chr(13)
        SQL = SQL + "        SUM(NVL(I.Ipi,0))                                           AS IpiCredito," + Chr(13)
        SQL = SQL + "        G.TipoMovimento                                             AS TipoMovimento," + Chr(13)
        SQL = SQL + "        I.Cfop                                                      AS Cfop," + Chr(13)
        SQL = SQL + "        '0000'                                                      AS Decreto," + Chr(13)
        SQL = SQL + "        SUM(NVL(I.Ipi,0))                                           AS IpiImposto," + Chr(13)
        SQL = SQL + "        SUM(I.ValorIcms + NVL(I.Fecp,0))                            AS IcmsImposto," + Chr(13)
        SQL = SQL + "        SUM(NVL(I.ValorIcms_Simples,0))                             AS IcmsImpostoSimples," + Chr(13)
        SQL = SQL + "        SUM(I.PisBase)                                              AS PisBase," + Chr(13)
        SQL = SQL + "        SUM(I.Pis)                                                  AS Pis," + Chr(13)
        SQL = SQL + "        SUM(I.CofinsBase)                                           AS CofinsBase," + Chr(13)
        SQL = SQL + "        SUM(I.Cofins)                                               AS Cofins," + Chr(13)
        SQL = SQL + "        SUM(NVL(I.ValorIcmsDifal,0))                                AS ValorIcmsDifal," + Chr(13)
        SQL = SQL + "        MAX(NVL(I.AliqSaida,0))                                     AS AliqSaida," + Chr(13)
        SQL = SQL + "        MAX(NVL(I.AliqEntrada,0))                                   AS AliqEntrada," + Chr(13)
        SQL = SQL + "        SUM(DECODE(NVL(I.Icms_Simples,0),0,0,NVL(I.SegFrete,0)))    AS SegFrete" + Chr(13)
        SQL = SQL + " FROM   EstGems G," + Chr(13)
        SQL = SQL + "        EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE  G.Registro = I.Registro" + Chr(13)
        '*************************************************************************************************************************
        '***************************************** SOMENTE ESTA PARTE SERÁ DIFERENTE *********************************************
        '*************************************************************************************************************************
        SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
        '*************************************************************************************************************************
       'SQL = SQL + " AND    G.Registro = '0100000001150296'" + Chr(13) '                                                                             'QuickACEss
        '*************************************************************************************************************************
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + "          I.Registro," + Chr(13)
        SQL = SQL + "               CASE WHEN NVL(I.Fecp,0) = 0" + Chr(13)
        SQL = SQL + "                    THEN I.Icms" + Chr(13)
        SQL = SQL + "                    ELSE I.Icms + 2" + Chr(13)
        SQL = SQL + "               END," + Chr(13)
        SQL = SQL + "          I.Icms," + Chr(13)
        SQL = SQL + "          G.TipoMovimento," + Chr(13)
        SQL = SQL + "          I.Cfop," + Chr(13)
        SQL = SQL + "          I.Cst," + Chr(13)
        SQL = SQL + "          I.Reducao," + Chr(13)
        SQL = SQL + "          G.ValorContabil," + Chr(13)
        SQL = SQL + "          G.SituacaoDocFiscal" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_EstGemsFiscaisRel SET" + Chr(13)
    SQL = SQL + " AliquotaSimples = 0," + Chr(13)
    SQL = SQL + " IcmsBaseSimples = NVL(IcmsBaseSimples,0)," + Chr(13)
    SQL = SQL + " IcmsImpostoSimples = NVL(IcmsImpostoSimples,0)" + Chr(13)
    '*****************************************************************************************************************************
    '********************************************* SOMENTE ESTA PARTE SERÁ DIFERENTE *********************************************
    '*****************************************************************************************************************************
    SQL = SQL + " WHERE Registro IN (SELECT Registro FROM   EstGems" + Chr(13)
    SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND   Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_EstGemsFiscaisRel F SET" + Chr(13)
    SQL = SQL + " AliquotasImples = (SELECT Max (NVL (I.Icms_Simples,0))" + Chr(13)
    SQL = SQL + "                      FROM   EstGemsItem I" + Chr(13)
    SQL = SQL + "                      WHERE F.Registro = I.Registro" + Chr(13)
    '*****************************************************************************************************************************
    '********************************************* SOMENTE ESTA PARTE SERÁ DIFERENTE *********************************************
    '*****************************************************************************************************************************
    SQL = SQL + "                      AND   I.Registro IN (SELECT Registro FROM   EstGems" + Chr(13)
    SQL = SQL + "                                           WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                           AND   Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + "                                          )" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "                      AND   NVL (I.BaseIcms_Simples,0) <>0" + Chr(13)
    SQL = SQL + "                     )" + Chr(13)
    SQL = SQL + " WHERE NVL (F.IcmsBaseSimples,0) <>0" + Chr(13)
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivEntradaRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivEntradaRel  AS SELECT * FROM LivEntrada WHERE 1=2"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
   'SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_LivEntradaRel  ADD (Cst   VARCHAR2(3))"
   'AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivEntradaTmpRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivEntradaTmpRel  AS SELECT * FROM LivEntrada WHERE 1=2"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
   'SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_LivEntradaTmpRel  ADD (Cst   VARCHAR2(3))"
   'AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
   'SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_LivEntradaTmpRel  ADD (ValorIcmsDifal   NUMBER(16,4)"
   'AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DELETE LivEntrada"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " SELECT EstGems.Registro," + Chr(13)
    SQL = SQL + "     EstGems.Empresa," + Chr(13)
    SQL = SQL + "     EstGems.PautaFiscal," + Chr(13)
    SQL = SQL + "     EstGems.ValorContabil AS ValorContabilGems," + Chr(13)
    SQL = SQL + "     EstGems.BaseIcms," + Chr(13)
    SQL = SQL + "     EstGems.Icms," + Chr(13)
    SQL = SQL + "     EstGems.UsuarioCadastro," + Chr(13)
    SQL = SQL + "     EstGems.RegFiscal," + Chr(13)
    SQL = SQL + "     EstGems.Data," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoData," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEspecie," + Chr(13)
    SQL = SQL + "     EstGems.Documento," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoSerie," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     Cep.UF AS UF," + Chr(13)
    SQL = SQL + "     NVL(EstGemsFiscais.Aliquota,0)+NVL(EstGemsFiscais.AliquotaSimples,0) AS Aliquota," + Chr(13)
    SQL = SQL + "     NVL(EstGemsFiscais.IcmsBase,0)+NVL(EstGemsFiscais.IcmsBaseSimples,0)+NVL(EstGemsFiscais.IcmsIsento,0)+NVL(EstGemsFiscais.IcmsOutras,0)+NVL(EstGemsFiscais.IcmsSt,0)+NVL(EstGemsFiscais.IpiCredito,0)+NVL(EstGemsFiscais.SegFrete,0) AS Contabil," + Chr(13)
    SQL = SQL + "     NVL(EstGemsFiscais.IcmsBase,0)+NVL(EstGemsFiscais.IcmsBaseSimples,0) AS IcmsBase," + Chr(13)
    SQL = SQL + "     NVL(EstGemsFiscais.IcmsImposto,0)+NVL(EstGemsFiscais.IcmsImpostoSimples,0) AS IcmsImposto," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsSt," + Chr(13)
    SQL = SQL + "     NVL(EstGemsFiscais.FecpSt,0) AS FecpSt," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsIsento," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IcmsOutras," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiBase," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiCredito," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiImposto," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiIsento," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiOutras," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.IpiCredito," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.TipoMovimento," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Decreto," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Cfop," + Chr(13)
    SQL = SQL + "     EstGemsFiscais.Cst," + Chr(13)
    SQL = SQL + "     Decode(EstGems.GnreValor,0,' ','X')AS Gnre," + Chr(13)
    SQL = SQL + "     EstGems.GnreData," + Chr(13)
    SQL = SQL + "     EstGems.GnreValor," + Chr(13)
    SQL = SQL + "     EstGems.GareValor," + Chr(13)
    SQL = SQL + "     EstGems.ObservacaoFiscal AS Observacao," + Chr(13)
    SQL = SQL + "     EstGems.InfComplementar AS Informacao," + Chr(13)
    SQL = SQL + "     EstGems.SituacaoDocfiscal," + Chr(13)
    SQL = SQL + "     (SELECT SUM(ValorIcmsDiferido) FROM EstGemsItem WHERE Registro = EstGems.Registro AND Cst = EstgemsFiscais.Cst AND Icms = EstGemsFiscais.Aliquota AND Cfop = EstGemsFiscais.Cfop) AS Diferimento," + Chr(13)
    SQL = SQL + "     (SELECT SUM(Total) FROM EstGemsItem WHERE Registro = EstGems.Registro AND Cst = EstgemsFiscais.Cst AND Icms = EstGemsFiscais.Aliquota AND Cfop = EstGemsFiscais.Cfop) AS TotalItem," + Chr(13)
    SQL = SQL + "     (SELECT SUM(Desconto) FROM EstGemsItem WHERE Registro = EstGems.Registro AND Cst = EstgemsFiscais.Cst AND Icms = EstGemsFiscais.Aliquota AND Cfop = EstGemsFiscais.Cfop) AS DescontoItem" + Chr(13)
    SQL = SQL + "     FROM EstGems," + Chr(13)
    SQL = SQL + "     " + "T" + UsuarioCodigo + "_EstGemsFiscaisRel EstGemsFiscais," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento" + Chr(13)
    SQL = SQL + "     WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + "     AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.EmpresaEntrada") + Chr(13)
    SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "EstGemsFiscais.Cfop") + Chr(13)
    SQL = SQL + " AND EstGems.Data BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + " AND EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
    SQL = SQL + " AND EstGems.DocumentoEspecie IN(SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X')" + Chr(13)
    SQL = SQL + " AND EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND EstGems.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms =" + MSqlStr("X") + ")"
    SQL = SQL + " AND EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
    SQL = SQL + " AND EstGemsFiscais.Cfop < " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
    SQL = SQL + " AND EstGems.SituacaoDocFiscal NOT IN('02','04')" + Chr(13)
    SQL = SQL + " AND (NVL(EstGemsFiscais.IcmsImposto,0)+NVL(EstGemsFiscais.IcmsImpostoSimples,0)  <>0" + Chr(13)
    SQL = SQL + "      OR NVL(EstGemsFiscais.IcmsBase,0)+NVL(EstGemsFiscais.IcmsBaseSimples,0)+NVL(EstGemsFiscais.IcmsIsento,0)+NVL(EstGemsFiscais.IcmsOutras,0)+NVL(EstGemsFiscais.IcmsSt,0)+NVL(EstGemsFiscais.IpiCredito,0)+NVL(EstGemsFiscais.SegFrete,0)  <> 0"
    SQL = SQL + "     )" + Chr(13)
   'SQL = SQL + " AND EstGems.Registro = '0100000000857849'"
    SQL = SQL + " UNION ALL" + Chr(13)
    SQL = SQL + " SELECT EstGems.Registro," + Chr(13)
    SQL = SQL + "     EstGems.Empresa," + Chr(13)
    SQL = SQL + "     EstGems.PautaFiscal," + Chr(13)
    SQL = SQL + "     0 AS ValorContabilGems," + Chr(13)
    SQL = SQL + "     0 AS BaseIcms," + Chr(13)
    SQL = SQL + "     0 AS Icms," + Chr(13)
    SQL = SQL + "     EstGems.UsuarioCadastro," + Chr(13)
    SQL = SQL + "     EstGems.RegFiscal," + Chr(13)
    SQL = SQL + "     EstGems.Data," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoData," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEspecie," + Chr(13)
    SQL = SQL + "     EstGems.Documento," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoSerie," + Chr(13)
    SQL = SQL + "     EstGems.DocumentoEmitente," + Chr(13)
    SQL = SQL + "     Cep.UF AS UF," + Chr(13)
    SQL = SQL + "     0 AS Aliquota," + Chr(13)
    SQL = SQL + "     0 AS Contabil," + Chr(13)
    SQL = SQL + "     0 AS IcmsBase," + Chr(13)
    SQL = SQL + "     0 AS IcmsImposto," + Chr(13)
    SQL = SQL + "     0 AS IcmsSt," + Chr(13)
    SQL = SQL + "     0 AS FecpSt," + Chr(13)
    SQL = SQL + "     0 AS IcmsIsento," + Chr(13)
    SQL = SQL + "     0 AS IcmsOutras," + Chr(13)
    SQL = SQL + "     0 AS IpiBase," + Chr(13)
    SQL = SQL + "     0 AS IpiCredito," + Chr(13)
    SQL = SQL + "     0 AS IpiImposto," + Chr(13)
    SQL = SQL + "     0 AS IpiIsento," + Chr(13)
    SQL = SQL + "     0 AS IpiOutras," + Chr(13)
    SQL = SQL + "     0 AS IpiCredito," + Chr(13)
    SQL = SQL + "     EstGems.TipoMovimento," + Chr(13)
    SQL = SQL + "     '0000' AS Decreto," + Chr(13)
    SQL = SQL + "     EstGems.Cfop," + Chr(13)
    SQL = SQL + "     NULL AS Cst," + Chr(13)
    SQL = SQL + "     Decode(EstGems.GnreValor,0,' ','X')AS Gnre," + Chr(13)
    SQL = SQL + "     EstGems.GnreData," + Chr(13)
    SQL = SQL + "     EstGems.GnreValor," + Chr(13)
    SQL = SQL + "     EstGems.GareValor," + Chr(13)
    SQL = SQL + "     EstGems.ObservacaoFiscal AS Observacao," + Chr(13)
    SQL = SQL + "     EstGems.InfComplementar AS Informacao," + Chr(13)
    SQL = SQL + "     EstGems.SituacaoDocfiscal," + Chr(13)
    SQL = SQL + "     0 AS Diferimento," + Chr(13)
    SQL = SQL + "     0 AS TotalItem," + Chr(13)
    SQL = SQL + "     0 AS DescontoItem" + Chr(13)
    SQL = SQL + "     FROM EstGems," + Chr(13)
    SQL = SQL + "     CadFornecedor," + Chr(13)
    SQL = SQL + "     Cep," + Chr(13)
    SQL = SQL + "     CadTipoMovimento" + Chr(13)
    SQL = SQL + "     WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
    SQL = SQL + "     AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "EstGems.EmpresaEntrada") + Chr(13)
    SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "EstGems.Cfop") + Chr(13)
    SQL = SQL + " AND EstGems.Data BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + " AND EstGems.DocumentoEspecie IN(SELECT Codigo FROM CobDocTipo WHERE  Fiscal = 'X')" + Chr(13)
    SQL = SQL + " AND EstGems.Cfop <> " + MSqlStr("9999") + Chr(13)
    SQL = SQL + " AND EstGems.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms ='X')" + Chr(13)
    SQL = SQL + " AND EstGems.Cfop < '5000'" + Chr(13)
    SQL = SQL + " AND EstGems.TipoMovimento = CADTIPOMOVIMENTO.CODIGO" + Chr(13)
    SQL = SQL + " AND CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
    SQL = SQL + " AND EstGems.SituacaoDocFiscal IN('04')" + Chr(13)
   'SQL = SQL + " AND EstGems.Registro = '0100000000857849'"
    SQL = SQL + " ORDER BY Data,Registro " + Chr(13)
    '*****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '*****************************************************************************************************************************
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    If Not (TblConsEstgems.EOF) Then
        TblConsEstgems.MoveFirst
        '*************************************************************************************************************************
        While Not (TblConsEstgems.EOF)
            If (TblConsEstgems("Contabil") <> 0 Or TblConsEstgems("IcmsImposto") <> 0) Or TblConsEstgems("SituacaoDocfiscal") = "04" Then
                '*****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '*****************************************************************************************************************
                Me.Caption = "Analisando GEMS:" + TblConsEstgems("Registro") + "..."
                '*****************************************************************************************************************
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEntradaTmpRel(" + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " Empresa," + Chr(13)
                SQL = SQL + " Usuario," + Chr(13)
                SQL = SQL + " RegFiscal," + Chr(13)
                SQL = SQL + " DataEntrada," + Chr(13)
                SQL = SQL + " DataEmissao," + Chr(13)
                SQL = SQL + " Especie," + Chr(13)
                SQL = SQL + " Numeracao," + Chr(13)
                SQL = SQL + " Serie," + Chr(13)
                SQL = SQL + " Fornecedor," + Chr(13)
                SQL = SQL + " TipoMovimento," + Chr(13)
                SQL = SQL + " Decreto," + Chr(13)
                SQL = SQL + " Gnre," + Chr(13)
                SQL = SQL + " GnreData," + Chr(13)
                SQL = SQL + " GnreValor," + Chr(13)
                SQL = SQL + " GareValor," + Chr(13)
                SQL = SQL + " NaturezaDip," + Chr(13)
                SQL = SQL + " Cfop," + Chr(13)
                SQL = SQL + " Cst," + Chr(13)
                SQL = SQL + " Ciopi," + Chr(13)
                SQL = SQL + " Referencia," + Chr(13)
                SQL = SQL + " UF," + Chr(13)
                SQL = SQL + " ValorContabil," + Chr(13)
                SQL = SQL + " PautaFiscal," + Chr(13)
                SQL = SQL + " IcmsOperacao," + Chr(13)
                SQL = SQL + " IcmsOperacao1," + Chr(13)
                SQL = SQL + " IcmsOperacao2," + Chr(13)
                SQL = SQL + " IcmsOperacao3," + Chr(13)
                SQL = SQL + " TipoTributacaoIcms," + Chr(13)
                SQL = SQL + " BaseCalculoIcms," + Chr(13)
                SQL = SQL + " AliquotaIcms," + Chr(13)
                SQL = SQL + " ImpostoIcms," + Chr(13)
                SQL = SQL + " IsentasIcms," + Chr(13)
                SQL = SQL + " OutrasIcms," + Chr(13)
                SQL = SQL + " IcmsST," + Chr(13)
                SQL = SQL + " Complemento," + Chr(13)
                SQL = SQL + " ValorIcmsDifal," + Chr(13)
                SQL = SQL + " IpiOperacao," + Chr(13)
                SQL = SQL + " IpiOperacao1," + Chr(13)
                SQL = SQL + " IpiOperacao2," + Chr(13)
                SQL = SQL + " IpiOperacao3," + Chr(13)
                SQL = SQL + " TipoTributacaoIpi," + Chr(13)
                SQL = SQL + " BaseCalculoIpi," + Chr(13)
                SQL = SQL + " AliquotaIpi," + Chr(13)
                SQL = SQL + " ImpostoIpi," + Chr(13)
                SQL = SQL + " IsentasIpi," + Chr(13)
                SQL = SQL + " OutrasIpi," + Chr(13)
                SQL = SQL + " Observacao)" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(TblConsEstgems("Registro")) + "," + Chr(13)                                                                       'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                                            'Empresa
                SQL = SQL + MSqlStr(MNull(TblConsEstgems("UsuarioCadastro"))) + "," + Chr(13)                                                         'Usuario
                SQL = SQL + MSqlStr(TblConsEstgems("RegFiscal")) + "," + Chr(13)                                                                      'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsEstgems("Data"): Mascara
                SQL = SQL + MascRetSql + "," + Chr(13)                                                                                                'DataEntrada
                MascTip = "##/##/####": MascCpo = TblConsEstgems("DocumentoData"): Mascara
                SQL = SQL + MascRetSql + "," + Chr(13)                                                                                                'DataEmissao
                SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEspecie")) + "," + Chr(13)                                                               'Especie
                SQL = SQL + MSqlStr(TblConsEstgems("Documento")) + "," + Chr(13)                                                                      'Numeracao
                If Not (IsNull(TblConsEstgems("DocumentoSerie"))) Then
                    SQL = SQL + MSqlStr(TblConsEstgems("DocumentoSerie")) + "," + Chr(13)                                                             'Serie
                Else
                    SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                                          'Serie
                End If
                SQL = SQL + MSqlStr(TblConsEstgems("DocumentoEmitente")) + "," + Chr(13)                                                              'Fornecedor
                SQL = SQL + MSqlStr(TblConsEstgems("TipoMovimento")) + "," + Chr(13)                                                                  'TipoMovimento
                SQL = SQL + MSqlStr(TblConsEstgems("Decreto")) + "," + Chr(13)                                                                        'Decreto
                SQL = SQL + MSqlStr(MNull(TblConsEstgems("Gnre"))) + "," + Chr(13)                                                                    'Gnre
                SQL = SQL + MSqlDat(MNull(TblConsEstgems("GnreData"))) + "," + Chr(13)                                                                'GnreData
                SQL = SQL + MSqlNum(MNull(TblConsEstgems("GnreValor"))) + "," + Chr(13)                                                               'GnreValor
                SQL = SQL + MSqlNum(MNull(TblConsEstgems("GareValor"))) + "," + Chr(13)                                                               'GareValor
                SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                             'NaturezaDip
                SQL = SQL + MSqlStr(TblConsEstgems("Cfop")) + "," + Chr(13)                                                                           'Cfop
                SQL = SQL + MSqlStr(TblConsEstgems("Cst")) + "," + Chr(13)                                                                            'Cst
                SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                             'Ciopi
                SQL = SQL + MSqlStr("  ") + "," + Chr(13)                                                                                             'Referencia
                SQL = SQL + MSqlStr(TblConsEstgems("UF")) + "," + Chr(13)                                                                             'Uf
                '*****************************************************************************************************************
                If TblConsEstgems("PautaFiscal") <> 0 And TblConsEstgems("BaseIcms") <> 0 Then
                    Pauta = TblConsEstgems("PautaFiscal") - TblConsEstgems("BaseIcms")
                Else
                    Pauta = 0
                End If
                If TblConsEstgems("SituacaoDocfiscal") = 6 And TblConsEstgems("ValorContabilGems") = 0 Then
                    SQL = SQL + MSqlNum(TblConsEstgems("ValorContabilGems")) + "," + Chr(13)
                ElseIf Right(TblConsEstgems("Cst"), 2) = "51" And TblConsEstgems("Diferimento") > 0 Then
                    SQL = SQL + MSqlNum(TblConsEstgems("TotalItem")) + "," + Chr(13)
                Else
                    If TblConsEstgems("IcmsBase") - TblConsEstgems("TotalItem") = TblConsEstgems("DescontoItem") Then
                        SQL = SQL + MSqlNum(TblConsEstgems("Contabil") - Pauta - TblConsEstgems("DescontoItem")) + "," + Chr(13)
                    Else
                        SQL = SQL + MSqlNum(TblConsEstgems("Contabil") - Pauta) + "," + Chr(13)                                                       'ValorContabil
                    End If
                End If
                '*****************************************************************************************************************
                SQL = SQL + MSqlNum(TblConsEstgems("PautaFiscal")) + "," + Chr(13)                                                                    'PautaFiscal
                '*****************************************************************************************************************
                TotOperacao = TblConsEstgems("IcmsBase") + TblConsEstgems("IcmsOutras") + TblConsEstgems("IcmsIsento")
                SQL = SQL + MSqlNum(TotOperacao) + "," + Chr(13)                                                                                      'IcmsOperacao
                Tip = "3"
                If MVal(TblConsEstgems("IcmsOutras")) <> 0 Or TotOperacao = 0 Then
                    Tip = "3"
                End If
                If MVal(TblConsEstgems("IcmsIsento")) <> 0 Then
                    Tip = "2"
                End If
                If MVal(TblConsEstgems("IcmsBase")) <> 0 Then
                    Tip = "1"
                End If
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + "," + Chr(13)                                                               'IcmsOperacao1
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + "," + Chr(13)                                                                     'IcmsOperacao2
               'IcmsOperacao3 = TblConsEstgems("IcmsOutras")         '                                                                                'TblConsEstGems ("IcmsSt") <<<<Darlan Pediu Pra Tirar porQue EstA MANDANDO No Campo Proprio
               'IcmsOperacao3 = TblConsEstgems("IcmsOutras") + TblConsEstgems("IcmsSt")                                                               '<<<<Processo#00248526 Pediu Para Voltar
               'If ChkSomaSt.Value = 1 Then
               '   IcmsOperacao3 = TblConsEstgems("IcmsOutras") + TblConsEstgems("IcmsSt")
               'Else
                IcmsOperacao3 = TblConsEstgems("IcmsOutras")
               'End If
                SQL = SQL + MSqlNum(IcmsOperacao3) + "," + Chr(13)                                                                                    'IcmsOperacao3
                SQL = SQL + MSqlStr(Tip) + "," + Chr(13)                                                                                              'TipoTributAcaoIcms
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsBase") - Pauta) + "," + Chr(13)                                                               'BaseCalculoIcms
                SQL = SQL + MSqlNum(TblConsEstgems("Aliquota")) + "," + Chr(13)                                                                       'AliquotaIcms
                Imposto = MVal(TblConsEstgems("IcmsImposto"))
                If Right(TblConsEstgems("Cfop"), 3) = "604" Then Imposto = TblConsEstgems("Icms")
                If TblConsEstgems("Icms") <> 0 And TblConsEstgems("Contabil") = 0 Then Imposto = TblConsEstgems("IcmsImposto")
                SQL = SQL + MSqlNum(Imposto) + "," + Chr(13)                                                                                          'ImpostoIcms
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsIsento")) + "," + Chr(13)                                                                     'IsentASIcms
                SQL = SQL + MSqlNum(TblConsEstgems("IcmsOutras")) + "," + Chr(13)                                                                     'OutrasIcms
                If ChkSomarIcmsRetido.Value = 0 Then
                    SQL = SQL + MSqlNum(TblConsEstgems("IcmsSt")) + "," + Chr(13)                                                                     'IcmsSt
                Else
                    SQL = SQL + MSqlNum(TblConsEstgems("IcmsSt") + TblConsEstgems("FecpSt")) + "," + Chr(13)
                End If
                COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsEstgems("IcmsOutras"))
                SQL = SQL + MSqlNum(COMPLEMENTO) + "," + Chr(13)                                                                                      'ComPlemento
                SQL = SQL + "(SELECT SUM(I.ValorIcmsDifal) FROM EstGemsItem I WHERE I.Registro = " + MSqlStr(TblConsEstgems("Registro")) + ")," + Chr(13) 'Valoricmsdifal
                TotOperacao = TblConsEstgems("IpiBase") + TblConsEstgems("IpiOutras") + TblConsEstgems("IpiIsento")
                SQL = SQL + MSqlNum(TotOperacao) + "," + Chr(13)                                                                                      'IpiOperacao
                Tip = "3"
                If MVal(TblConsEstgems("IpiOutras")) <> 0 Or TotOperacao = 0 Then
                    Tip = "3"
                End If
                If MVal(TblConsEstgems("IpiIsento")) <> 0 Then
                    Tip = "2"
                End If
                If MVal(TblConsEstgems("IpiBase")) <> 0 Then
                    Tip = "1"
                End If
                SQL = SQL + MSqlNum(TblConsEstgems("IpiBase")) + "," + Chr(13)                                                                        'IpiOperacao1
                SQL = SQL + MSqlNum(TblConsEstgems("IpiIsento")) + "," + Chr(13)                                                                      'IpiOperacao2
                SQL = SQL + MSqlNum(TblConsEstgems("IpiOutras")) + "," + Chr(13)                                                                      'IpiOperacao3
                SQL = SQL + MSqlStr(Tip) + "," + Chr(13)                                                                                              'TipoTributAcaoIpi
                SQL = SQL + MSqlNum(TblConsEstgems("IpiBase")) + "," + Chr(13)                                                                        'BaseCalculoIpi
                If TblConsEstgems("IpiBase") <> 0 Then
                    AliquotaIpi = TblConsEstgems("IpiCredito") / TblConsEstgems("IpiBase") * 100
                Else
                    AliquotaIpi = 0
                End If
                SQL = SQL + MSqlNum(AliquotaIpi) + "," + Chr(13)                                                                                      'AliquotaIpi
                If IntegracaoTerceiros = False Then
                    SQL = SQL + MSqlNum(TblConsEstgems("IpiImposto")) + "," + Chr(13)                                                                 'ImpostoIpi
                Else
                    SQL = SQL + MSqlNum(TblConsEstgems("IpiCredito")) + "," + Chr(13)                                                                 'ImpostoIpi
                End If
                SQL = SQL + MSqlNum(TblConsEstgems("IpiIsento")) + "," + Chr(13)                                                                      'IsentASIpi
                SQL = SQL + MSqlNum(TblConsEstgems("IpiOutras")) + "," + Chr(13)                                                                      'OutrasIpi
                If PFormat(TblConsEstgems("SituacaoDocFiscal"), "##") = "02" Then
                    SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ")"                                                                                'Observacao
                ElseIf PFormat(TblConsEstgems("SituacaoDocFiscal"), "##") = "04" Then
                    SQL = SQL + MSqlStr("NOTA FISCAL DENEGADA") + ")"                                                                                 'Observacao
                ElseIf PFormat(TblConsEstgems("SituacaoDocFiscal"), "##") = "08" Then
                    SQL = SQL + MSqlStr(MNull(TblConsEstgems("Informacao"))) + ")"                                                                    'Observacao
                Else
                    If ChkObs.Value = 1 Then
                        SQL = SQL + MSqlStr(MNull(TblConsEstgems("Observacao"))) + ")"                                                                'Observacao
                    Else
                        SQL = SQL + MSqlStr(" ") + ")"                                                                                                'Observacao
                    End If
                End If
                AbreTabela.SqlSELECT (SQL)
            End If
            TblConsEstgems.MoveNext
        Wend
        '*************************************************************************************************************************
    Else
        '*************************************************************************************************************************
        SQL = " SELECT Codigo FROM CadFornecedor" + Chr(13)
        SQL = SQL + " WHERE cnpjcpf IN(SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
        SQL = SQL + " ORDER BY Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Fornecedor = TblCons("Codigo")
        Set TblCons = Nothing
        '*************************************************************************************************************************
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEntradaRel(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Usuario," + Chr(13)
        SQL = SQL + " RegFiscal," + Chr(13)
        SQL = SQL + " DataEntrada," + Chr(13)
        SQL = SQL + " DataEmissao," + Chr(13)
        SQL = SQL + " Especie," + Chr(13)
        SQL = SQL + " Numeracao," + Chr(13)
        SQL = SQL + " Serie," + Chr(13)
        SQL = SQL + " Fornecedor)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr("00000000") + "," + Chr(13)                                                                                               'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                                                    'Empresa
        SQL = SQL + MSqlStr(MNull(TblConsEstgems("UsuarioCadastro"))) + "," + Chr(13)                                                                 'Usuario
        SQL = SQL + MSqlStr("00000000") + "," + Chr(13)                                                                                               'RegFiscal
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                                                                                       'DataEntrada
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                                                                                       'DataEmissao
        SQL = SQL + MSqlStr("00") + "," + Chr(13)                                                                                                     'Especie
        SQL = SQL + MSqlStr("000000") + "," + Chr(13)                                                                                                 'Numeracao
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                                                      'Serie
        SQL = SQL + MSqlStr(Fornecedor) + ")" + Chr(13)                                                                                               'Fornecedor
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    Set TblConsEstgems = Nothing
    '*****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEntradaRel SELECT DISTINCT * FROM " + "T" + UsuarioCodigo + "_LivEntradaTmpRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
   'SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_LivEntradaRel  ADD (Fecp   NUMBER(16,4))"
   'AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
   'SQL = "ALTER TABLE " + "T" + UsuarioCodigo + "_LivEntradaRel  ADD (FecpSt NUMBER(16,4))"
   'AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " UPDATE  " + "T" + UsuarioCodigo + "_LivEntradaRel R SET" + Chr(13)
    SQL = SQL + " (Fecp,FecpSt) = (SELECT SUM(NVL(I.Fecp,0)),SUM(NVL(I.FecpSt,0))" + Chr(13)
    SQL = SQL + "                  FROM EstGemsItem I" + Chr(13)
    SQL = SQL + "                  WHERE R.Registro = I.Registro" + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (SELECT 1" + Chr(13)
    SQL = SQL + "               FROM EstGemsItem I" + Chr(13)
    SQL = SQL + "               WHERE R.Registro = I.Registro" + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    If ChkSomaSt.Value = 1 Then
        SQL = " UPDATE  " + "T" + UsuarioCodigo + "_LivEntradaRel SET" + Chr(13)
        SQL = SQL + " OutrasIcms = OutrasIcms + IcmsSt," + Chr(13)
        SQL = SQL + " IcmsOperacao3 = IcmsOperacao3 + IcmsSt"
        AbreTabela.SqlSELECT (SQL)
        If ChkSomarIcmsRetido.Value = 0 Then
            SQL = " UPDATE  " + "T" + UsuarioCodigo + "_LivEntradaRel SET" + Chr(13)
            SQL = SQL + " IcmsSt = 0" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivEntradaRes"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEntradaRes AS" + Chr(13)
    SQL = SQL + " SELECT Empresa," + Chr(13)
    SQL = SQL + "        Cfop," + Chr(13)
    SQL = SQL + "        Decreto," + Chr(13)
    SQL = SQL + "        AliquotaIcms," + Chr(13)
    SQL = SQL + "        SUM(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + "        SUM(ImpostoIcms) AS ImpostoIcms," + Chr(13)
    SQL = SQL + "        SUM(IsentaSIcms) AS IsentaSIcms," + Chr(13)
    SQL = SQL + "        SUM(OutrasIcms) AS OutrasIcms," + Chr(13)
    SQL = SQL + "        SUM(Complemento) AS Complemento," + Chr(13)
    SQL = SQL + "        SUM(ValorContabil) AS ValorContabil," + Chr(13)
    SQL = SQL + "        SUM(PautaFiscal) AS PautaFiscal" + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivEntradaRel" + Chr(13)
    SQL = SQL + " GROUP BY  Empresa," + Chr(13)
    SQL = SQL + "           Cfop," + Chr(13)
    SQL = SQL + "           Decreto," + Chr(13)
    SQL = SQL + "           AliquotaIcms" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '*****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = Replace(Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), "?", TipoEmpresa), UCase(".RPT"), "") + ".RPT"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEntrada.rpt") Then Sql_LivEntrada
    If UCase(Rpt) = UCase("LivEntradaAlf.rpt") Then Sql_LivEntradaAlf
    If UCase(Rpt) = UCase("LivEntradaCst.rpt") Then Sql_LivEntradaCst
    If UCase(Rpt) = UCase("LivEntradaCstAlf.rpt") Then Sql_LivEntradaCstAlf
    If UCase(Rpt) = UCase("LivEntradaCi.rpt") Then Sql_LivEntradaCI
    If UCase(Rpt) = UCase("LivEntradaCDST.rpt") Then Sql_LivEntradaCDST
    If UCase(Rpt) = UCase("LivEntradaDifal.rpt") Then Sql_LivEntradaDifal
    If UCase(Rpt) = UCase("LivEntrada_Ipi.rpt") Then Sql_LivEntrada_Ipi
    '*****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEntrada.rpt") Then
    
        '*************************************************************************************************************************
        RptSub = "LivEntradaSubCfop.rpt"
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntrada_LivEntradaSubCfop
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEntradaAlf.rpt") Then
        '*************************************************************************************************************************
        RptSub = "LivEntradaSubCfop.rpt"
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntrada_LivEntradaSubCfop
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEntradaCst.rpt") Then
        '*************************************************************************************************************************
        RptSub = "LivEntradaSubCfop.rpt"
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntradaCst_LivEntradaSubCfop
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEntradaCstAlf.rpt") Then
        '*************************************************************************************************************************
        RptSub = "LivEntradaSubCfop.rpt"
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntradaCst_LivEntradaSubCfop
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEntradaCi.rpt") Then
        '*************************************************************************************************************************
        RptSub = "LivEntradaResII.rpt"
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivEntradaResII.rpt") Then Sql_LivEntradaCi_LivEntradaResII
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEntradaCDST.rpt") Then
        '*************************************************************************************************************************
        RptSub = "LivEntradaResII.rpt"
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivEntradaResII.rpt") Then Sql_LivEntradaCDST_LivEntradaResII
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEntradaDifal.rpt") Then
        '*************************************************************************************************************************
        RptSub = "LivEntradaSubCfop.rpt"
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntrada_LivEntradaSubCfop
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
    Termometro.Visible = False
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntrada()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Observacao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao1," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao2," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao3," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "     CadFornecedor.IeRg," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntradaAlf()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Observacao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao1," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao2," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao3," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "     CadFornecedor.IeRg," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao ASC," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntrada_LivEntradaSubCfop()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivEntradaRes.Empresa," + Chr(13)
    SQL = SQL + "         LivEntradaRes.Cfop," + Chr(13)
    SQL = SQL + "         LivEntradaRes.Decreto," + Chr(13)
    SQL = SQL + "         LivEntradaRes.AliquotaIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.ImpostoIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.IsentaSIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.OutrasIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.ComPlemento," + Chr(13)
    SQL = SQL + "         LivEntradaRes.ValorContabil," + Chr(13)
    SQL = SQL + "         LivEntradaRes.PautaFiscal" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRes LivEntradaRes" + Chr(13)
    SQL = SQL + " ORDER BY LivEntradaRes.Cfop Asc" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntradaCst()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "        LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "        LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "        LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "        LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "        LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "        LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "        LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "        LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Observacao," + Chr(13)
    SQL = SQL + "        LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "        LivEntradaRel.IcmsOperacao1," + Chr(13)
    SQL = SQL + "        LivEntradaRel.IcmsOperacao2," + Chr(13)
    SQL = SQL + "        LivEntradaRel.IcmsOperacao3," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "        LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "        CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "        CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "        CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "        CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "        CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "        CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "        CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "        CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "        CadFornecedor.IeRg," + Chr(13)
    SQL = SQL + "        CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "        WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "        WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "        CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "        CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + " LivEntradaRel.DataEntrada ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntradaCstAlf()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "        LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "        LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "        LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "        LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "        LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "        LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "        LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "        LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Observacao," + Chr(13)
    SQL = SQL + "        LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "        LivEntradaRel.IcmsOperacao1," + Chr(13)
    SQL = SQL + "        LivEntradaRel.IcmsOperacao2," + Chr(13)
    SQL = SQL + "        LivEntradaRel.IcmsOperacao3," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "        LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "        LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "        CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "        CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "        CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "        CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "        CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "        CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "        CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "        CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "        CadFornecedor.IeRg," + Chr(13)
    SQL = SQL + "        CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "        WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "        WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "        CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "        CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + " LivEntradaRel.DataEntrada ASC," + Chr(13)
    SQL = SQL + " CadFornecedor.Razao ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntradaCst_LivEntradaSubCfop()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "         LivEntradaRes.Empresa," + Chr(13)
    SQL = SQL + "         LivEntradaRes.Cfop," + Chr(13)
    SQL = SQL + "         LivEntradaRes.Decreto," + Chr(13)
    SQL = SQL + "         LivEntradaRes.AliquotaIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.ImpostoIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.IsentaSIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.OutrasIcms," + Chr(13)
    SQL = SQL + "         LivEntradaRes.ComPlemento," + Chr(13)
    SQL = SQL + "         LivEntradaRes.ValorContabil," + Chr(13)
    SQL = SQL + "         LivEntradaRes.PautaFiscal" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRes LivEntradaRes" + Chr(13)
    SQL = SQL + " ORDER BY LivEntradaRes.Cfop Asc" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntradaCI()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Observacao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.RegFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao1," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao2," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao3," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "     CadFornecedor.IeRg," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa = WorkEmpObs.Empresa AND   LivEntradaRel.Fornecedor = CadFornecedor.Codigo AND   LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntradaCi_LivEntradaResII()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntradaCDST()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Observacao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao1," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao2," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao3," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "     CadFornecedor.IeRg," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada ASC," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntradaCDST_LivEntradaResII()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntradaDifal()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Observacao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao1," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao2," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao3," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorIcmsDifal," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "     CadFornecedor.IeRg," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.ValorIcmsDifal<>0" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntrada_Ipi()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Observacao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IpiOperacao1," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IpiOperacao2," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IpiOperacao3," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "     CadFornecedor.IeRg," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub TxtDatMin_GotFocus()
    If TxtDatMin = "" Then TxtDatMin = MDataPri(TblWorkEmp("Data"))
    CmdAtualizar.Enabled = True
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
    If TxtDatMin <> "" Then
       If Format(TxtDatMin, "MM/YYYY") <> Format(TblWorkEmp("Data"), "MM/YYYY") Then
           MsgBox "Informe Data dentro do Mês selecionado ...", vbExclamation, "Atenção !!!"
           TxtDatMin = ""
           TxtDatMin.SetFocus
           Exit Sub
       End If
       If Carregando = False Then ListaCfop.Clear
       CmdAtualizar.Enabled = True
       TxtDatMax.SetFocus
       TxtDatMax.SelStart = 0
       TxtDatMax.SelLength = Len(TxtDatMax)
    End If
End Sub
Private Sub TxtDatMax_GotFocus()
    If TxtDatMax = "" Then TxtDatMax = MDataUlt(TblWorkEmp("Data"))
    CmdAtualizar.Enabled = True
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
        If TxtDatMax <> "" Then
            If Format(TxtDatMax, "MM/YYYY") <> Format(TblWorkEmp("Data"), "MM/YYYY") Then
                MsgBox "Informe Data dentro do Mês selecionado ...", vbExclamation, "Atenção !!!"
                TxtDatMax = ""
                TxtDatMax.SetFocus
                Exit Sub
            End If
            If Carregando = False Then ListaCfop.Clear
            CmdAtualizar.Enabled = True
            CmdAtualizar.SetFocus
            Exit Sub
        End If
    End If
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
    If TxtDatMax <> "" Then
        If Format(TxtDatMax, "MM/YYYY") <> Format(TblWorkEmp("Data"), "MM/YYYY") Then
            MsgBox "Informe Data dentro do Mês selecionado ...", vbExclamation, "Atenção !!!"
            TxtDatMax = ""
            TxtDatMax.SetFocus
            Exit Sub
        End If
        If Carregando = False Then ListaCfop.Clear
        CmdAtualizar.Enabled = True
    End If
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
Private Sub TxtLivro_GotFocus()
    TxtLivro.SelStart = 0
    TxtLivro.SelLength = Len(TxtLivro)
    TxtLivro.BackColor = &H80000016
End Sub
Private Sub TxtLivro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLivro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLivro_LostFocus()
    If Len(TxtLivro) <> 0 Then
        MascTip = "###": MascCpo = TxtLivro: Mascara: TxtLivro = MascRet
    End If
    TxtLivro.BackColor = &H80000005
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

