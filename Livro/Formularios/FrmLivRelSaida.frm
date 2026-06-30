VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelSaida 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Registro de Saídas"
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
   Icon            =   "FrmLivRelSaida.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin VB.Frame FraAguarde 
      Height          =   6375
      Left            =   10200
      TabIndex        =   27
      Top             =   5820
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
         TabIndex        =   28
         Top             =   2310
         Width           =   5955
      End
   End
   Begin VB.CheckBox ChkZerar411 
      Caption         =   "Zerar ICMS para CFOP final 411 e CST diferente de 10 e 70"
      Height          =   210
      Left            =   6100
      TabIndex        =   25
      Top             =   3990
      Value           =   1  'Checked
      Width           =   5000
   End
   Begin VB.CommandButton CmdAtualizar 
      Caption         =   "&Filtrar CFOP"
      Height          =   885
      Left            =   9330
      Picture         =   "FrmLivRelSaida.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3090
      Width           =   1755
   End
   Begin VB.CheckBox ChkEmpresaTodos 
      Caption         =   "Check1"
      Height          =   210
      Left            =   5790
      TabIndex        =   26
      Top             =   30
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.CheckBox ChkCfopTodos 
      Caption         =   "Check1"
      Height          =   210
      Left            =   6150
      TabIndex        =   2
      Top             =   30
      Width           =   195
   End
   Begin VB.CheckBox ChkInfComp 
      Caption         =   "Trazer Informação complementar"
      Height          =   210
      Left            =   6100
      TabIndex        =   24
      Top             =   3700
      Width           =   3000
   End
   Begin VB.CheckBox ChkEcf 
      Caption         =   "Vendas Exclusivamente com ECFs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   6100
      TabIndex        =   21
      Top             =   3090
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.OptionButton OptEcf 
      Caption         =   "Geral"
      Height          =   210
      Index           =   2
      Left            =   8250
      TabIndex        =   19
      Top             =   3450
      Value           =   -1  'True
      Width           =   795
   End
   Begin VB.OptionButton OptEcf 
      Caption         =   "Ecfs"
      Height          =   210
      Index           =   1
      Left            =   7470
      TabIndex        =   18
      Top             =   3450
      Width           =   675
   End
   Begin VB.OptionButton OptEcf 
      Caption         =   "Notas Fiscais"
      Height          =   210
      Index           =   0
      Left            =   6100
      TabIndex        =   17
      Top             =   3450
      Width           =   1335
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
      Left            =   6100
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   255
      Width           =   4965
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
      Left            =   5790
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   15
      Top             =   255
      Visible         =   0   'False
      Width           =   300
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
         Picture         =   "FrmLivRelSaida.frx":0894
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
      Begin VB.CommandButton CmdFiltrar 
         Caption         =   "&Imprimir"
         Height          =   400
         Left            =   120
         TabIndex        =   13
         Top             =   1530
         Width           =   1500
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   400
         Left            =   3270
         TabIndex        =   14
         Top             =   1500
         Width           =   1500
      End
      Begin VB.CommandButton CmdImprimir 
         Height          =   400
         Left            =   2430
         TabIndex        =   20
         Top             =   1500
         Visible         =   0   'False
         Width           =   240
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   1890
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
      TabIndex        =   22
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
         TabIndex        =   23
         Top             =   360
         Width           =   5355
      End
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "CFOPs"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   6100
      TabIndex        =   0
      Top             =   15
      Width           =   4965
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "EMPRESAS"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   5790
      TabIndex        =   16
      Top             =   15
      Visible         =   0   'False
      Width           =   300
   End
End
Attribute VB_Name = "FrmLivRelSaida"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim TabelaDestinatario As String
Dim ValorImposto As Double
Dim Selecionando As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    CmdImprimir.Enabled = False
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
   '*****************************************************************************************************************************
    Termometro.Visible = False
   '*****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    FraAguarde.Top = 0
    FraAguarde.Left = 0
    '****************************************************************************************************************************
    Me.Show: DoEvents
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
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT Registro FROM VendaPedido"
    SQL = SQL + " WHERE CFOP IN('5101','6101','5102','6102')"
    SQL = SQL + " AND DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax)
    SQL = SQL + " AND ROWNUM = 1"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        ChkEcf.Value = 0
    Else
        'ChkEcf.Value = 1
    End If
    Set TblCons = Nothing
   '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario"
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************************
    ListaEmpresa.Clear
    '******************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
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
    CarregaCfop
    '******************************************************************************************************************
    CmdAtualizar.Enabled = True
    '******************************************************************************************************************
    ListaCfop.SetFocus
    '******************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivSaidaTmp "
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaidaTmp   AS SELECT * FROM LivSaida WHERE 1=2"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
End Sub
Private Sub OptEcf_Click(Index As Integer)
    ListaCfop.Clear
    ChkCfopTodos.Value = 0
    CmdAtualizar.Enabled = True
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
    ListaCfop.Clear
    ChkCfopTodos.Value = 0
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
    On Error Resume Next
    ListaCfop.ListIndex = -1
    ListaCfop.TopIndex = 0
End Sub
Private Sub ListaEmpresa_Click()
    If Selecionando = True Then Exit Sub
    ListaCfop.Clear
    ChkCfopTodos.Value = 0
    CmdAtualizar.Enabled = True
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
    ListaCfop.Clear
    ChkCfopTodos.Value = 0
    If PLstCount(ListaEmpresa) <> 0 Then
        SQL = " SELECT Codigo,Nome" + Chr(13)
        SQL = SQL + " FROM LivCfop" + Chr(13)
        SQL = SQL + " WHERE Codigo IN ("
        If OptEcf(0).Value = True Or OptEcf(2).Value = True Then
            SQL = SQL + "                  SELECT F.Cfop" + Chr(13)
            SQL = SQL + "                  FROM   VendaPedido G,VendaPedidoFiscais F,CadTipoMovimento T" + Chr(13)
            SQL = SQL + "                  WHERE  G.Registro = F.Registro" + Chr(13)
            SQL = SQL + "                  AND    F.TipoMovimento = T.Codigo" + Chr(13)
            SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
            SQL = SQL + "                  AND    G.DataPedido " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
            SQL = SQL + "                  AND    G.EntSai = 'S'" + Chr(13)
            SQL = SQL + "                  AND    G.Cfop <> " + MSqlStr("9999") + Chr(13)
            SQL = SQL + "                  AND    F.Cfop >= " + MSqlStr("5000") + Chr(13)
            SQL = SQL + "                  AND    T.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + "                  AND    T.LivrosIcms =" + MSqlStr("X") + Chr(13)
        End If
        If OptEcf(2).Value = True Then
            SQL = SQL + "                  UNION  " + Chr(13)
        End If
        If OptEcf(1).Value = True Or OptEcf(2).Value = True Then
            SQL = SQL + "                  SELECT F.Cfop" + Chr(13)
            SQL = SQL + "                  FROM   VendaEcf G,VendaEcfFiscais F,CadTipoMovimento T" + Chr(13)
            SQL = SQL + "                  WHERE  G.Registro = F.Registro" + Chr(13)
            SQL = SQL + "                  AND    F.TipoMovimento = T.Codigo" + Chr(13)
            SQL = SQL + "                 " + PLstSel("A", ListaEmpresa, 2, "L", True, "G.Empresa") + Chr(13)
            SQL = SQL + "                  AND    G.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
            SQL = SQL + "                  AND    T.LivrosIcms =" + MSqlStr("X") + Chr(13)
        End If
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
    Print #1, MLeftSt("Registro de Padrão", 40) + "LivSaidaC.rpt"
    Print #1, MLeftSt("Registro de Saída-Dat/Reg/Esp/TMov/Aliq", 40) + "LivSaidaCI.rpt"
    Print #1, MLeftSt("Registro de Saída-Ipi", 40) + "LivSaidaC_Ipi.rpt"
    Close #1
    '****************************************************************************************************************************
    'MLeftSt("Registro de Data", 40) + "LivSaidaCD.rpt"
    'MLeftSt("Registro de Data-500 Pag", 40) + "LivSaidaCD500.rpt"
    'MLeftSt("Registro de Margem-Frente/Verso-Dat/Doc/Cfop/Aliq", 40) + "LivSaidaCM.rpt"
    'MLeftSt("Registro de Saída-Dat/Esp/Doc/TMov/Aliq", 40) + "LivSaidaCIDat.rpt"
    'MLeftSt("Registro de Saída-Esp/Doc/Dat/TMov/Aliq", 40) + "LivSaidaCIDoc.rpt"
    'MLeftSt("Registro de Saídas", 40) + "LivSaida.rpt"
    'MLeftSt("Registro de Saídas-500 Pag", 40) + "LivSaida500.rpt"
    'MLeftSt("Registro de Saídas-Cst", 40) + "LivSaidaCstC.rpt"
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
       ListaCfop.Clear
       ChkCfopTodos.Value = 0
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
            ListaCfop.Clear
            ChkCfopTodos.Value = 0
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
        ListaCfop.Clear
        ChkCfopTodos.Value = 0
        CmdAtualizar.Enabled = True
    End If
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
Private Sub CmdFiltrar_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If PLstCount(ListaCfop) = 0 Then
        MsgBox "Selecione pelo menos um Cfop ...", vbExclamation, "Atenção !!!"
        If CmdAtualizar.Enabled = True Then
           ListaCfop.SetFocus
        Else
           CmdAtualizar.Enabled = True
           CmdAtualizar.SetFocus
        End If
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtDatMin = "" Or TxtDatMax = "" Then
        MsgBox "Verifique datas sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtDatMin.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
        If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    Dim VrIcmsSt As Double
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: DatMin = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: DatMax = MascRetSql
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_LivSaidaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If OptEcf(0).Value = True Or OptEcf(2).Value = True Then
        '************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_VendaPedidoFiscaisRel"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_VendaPedidoFiscaisRel AS " + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Vi.Registro," + Chr(13)
        SQL = SQL + " Vi.Aliquota," + Chr(13)
        SQL = SQL + " Vi.IcmsBase," + Chr(13)
        SQL = SQL + " Vi.IcmsSt," + Chr(13)
        SQL = SQL + " Vi.IcmsIsento," + Chr(13)
        SQL = SQL + " Vi.IcmsOutras," + Chr(13)
        SQL = SQL + " Vi.IpiBase," + Chr(13)
        SQL = SQL + " Vi.IpiIsento," + Chr(13)
        SQL = SQL + " Vi.IpiOutras," + Chr(13)
        SQL = SQL + " Vi.IpiCredito," + Chr(13)
        SQL = SQL + " Vi.TipoMovimento," + Chr(13)
        SQL = SQL + " Vi.Cfop," + Chr(13)
        SQL = SQL + " Vi.Decreto," + Chr(13)
        If ChkZerar411.Value = 1 Then
            SQL = SQL + " CASE WHEN (SUBSTR(Vi.Cfop,2) = '411' AND SUBSTR(Vi.Cst,2) NOT IN ('10', '70')) THEN 0 Else Vi.IcmsImposto END AS IcmsImposto," + Chr(13)
        Else
            SQL = SQL + " Vi.IcmsImposto," + Chr(13)
        End If
        SQL = SQL + " Vi.IpiImposto," + Chr(13)
        SQL = SQL + " Vi.PisBase," + Chr(13)
        SQL = SQL + " Vi.Pis," + Chr(13)
        SQL = SQL + " Vi.CofinsBase," + Chr(13)
        SQL = SQL + " Vi.Cofins," + Chr(13)
        SQL = SQL + " Vi.Cst," + Chr(13)
        SQL = SQL + " Vi.ReducaoIcms," + Chr(13)
        SQL = SQL + " CASE WHEN E.RegTrib = '04'" + Chr(13)
        SQL = SQL + "      THEN Vi.Aliquota" + Chr(13)
        SQL = SQL + "      ELSE 0" + Chr(13)
        SQL = SQL + " END AS  AliquotasImples," + Chr(13)
        SQL = SQL + " CASE WHEN E.RegTrib = '04'" + Chr(13)
        SQL = SQL + "      THEN Vi.IcmsBase" + Chr(13)
        SQL = SQL + "      ELSE 0" + Chr(13)
        SQL = SQL + " END AS  IcmsBaseSimples," + Chr(13)
        SQL = SQL + " CASE WHEN E.RegTrib = '04'" + Chr(13)
        SQL = SQL + "      THEN Vi.IcmsBase" + Chr(13)
        SQL = SQL + "      ELSE 0" + Chr(13)
        SQL = SQL + " END AS  IcmsImpostoSimples" + Chr(13)
        SQL = SQL + " FROM" + Chr(13)
        SQL = SQL + "      (SELECT" + Chr(13)
        SQL = SQL + "               V.Empresa," + Chr(13)
        SQL = SQL + "               I.Registro," + Chr(13)
        SQL = SQL + "               CASE WHEN NVL(I.Fecp,0) = 0" + Chr(13)
        SQL = SQL + "                    THEN I.Icms" + Chr(13)
        SQL = SQL + "                    ELSE I.Icms + 2" + Chr(13)
        SQL = SQL + "               END  Aliquota," + Chr(13)
        SQL = SQL + "               SUM (I.BaseIcms) AS IcmsBase," + Chr(13)
        SQL = SQL + "               SUM (NVL(I.ValorIcmsSt,0)) AS IcmsSt," + Chr(13)
        SQL = SQL + "               CASE WHEN ((SUBSTR (I.Cst,2,2) IN ('20','51','70','90')) AND (SUM(I.Reducao) > 0) AND (SUM(I.BaseIcms) > 0)) THEN SUM(I.Total-I.BaseIcms-I.ValorIcmsSt-I.ValorIpi-I.ValorOutras)" + Chr(13)
        SQL = SQL + "                    WHEN L.Tipo = 'IS' THEN SUM (ROUND(I.ValorGlobal,2)+I.Segfrete-I.Desconto+(CASE WHEN I.ValorIpi = 0 THEN (I.Total - (ROUND(I.ValorGlobal,2)- I.Desconto)) ELSE 0 END)) ELSE 0 END AS IcmsIsento," + Chr(13)
        SQL = SQL + "               CASE WHEN (L.Tipo IN ('OU', 'ST') AND SUM(I.BaseIcms) = 0) THEN SUM(ROUND(I.Valorglobal,2) - I.Desconto) ELSE 0 END" + Chr(13)
        SQL = SQL + "               + CASE WHEN SUBSTR(I.Cst,2) = '60' AND SUM(I.Total - (ROUND(I.ValorGlobal,2)-I.Desconto) - I.ValorIpi) > 0 THEN SUM(I.Total - (ROUND(I.ValorGlobal,2)-I.Desconto) - I.ValorIpi)" + Chr(13)
        SQL = SQL + "                      WHEN (SUM(I.Total - (ROUND(I.ValorGlobal,2)- I.Desconto)) = SUM(I.ValorOutras)) THEN SUM(I.ValorOutras) " + Chr(13)
        SQL = SQL + "                      WHEN (SUBSTR(I.Cst,2) IN ('00', '10', '51') AND SUM(I.BaseIcms) > 0 AND SUM(I.ValorIpi) = 0) THEN SUM(I.Total-I.BaseIcms-I.ValorIcmsSt) ELSE 0 END AS IcmsOutras," + Chr(13)
        SQL = SQL + "               SUM (I.BaseIpi) AS IpiBase," + Chr(13)
        SQL = SQL + "               CASE WHEN I.Ipi = 0" + Chr(13)
        SQL = SQL + "                    THEN SUM (I.BaseIpi)" + Chr(13)
        SQL = SQL + "                    ELSE 0" + Chr(13)
        SQL = SQL + "               END AS IpiIsento," + Chr(13)
        SQL = SQL + "               0 AS IpiOutras," + Chr(13)
        SQL = SQL + "               SUM (I.ValorIpi) AS IpiCredito," + Chr(13)
        SQL = SQL + "               V.TipoMovimento," + Chr(13)
        SQL = SQL + "               I.Cfop," + Chr(13)
        SQL = SQL + "               LPAD (I.Decreto,4,'0') AS Decreto," + Chr(13)
        SQL = SQL + "               SUM(" + Chr(13)
        SQL = SQL + "                    CASE WHEN NVL(I.Fecp,0) = 0" + Chr(13)
        SQL = SQL + "                         THEN I.ValorIcms " + Chr(13)
        SQL = SQL + "                         ELSE I.ValorIcms+NVL(I.Fecp,0) " + Chr(13)
        SQL = SQL + "                    END" + Chr(13)
        SQL = SQL + "                   ) AS IcmsImposto , " + Chr(13)
        SQL = SQL + "               SUM (I.Valor_Ipi) AS IpiImposto," + Chr(13)
        SQL = SQL + "               SUM (I.PisBase) AS PisBase," + Chr(13)
        SQL = SQL + "               SUM (I.Pis) AS Pis," + Chr(13)
        SQL = SQL + "               SUM (I.CofinsBase) AS CofinsBase," + Chr(13)
        SQL = SQL + "               SUM (I.Cofins) AS Cofins," + Chr(13)
        SQL = SQL + "               I.Cst," + Chr(13)
        SQL = SQL + "               CASE WHEN SUBSTR (I.Cst,2,2) IN ('20','70')" + Chr(13)
        SQL = SQL + "                    THEN SUM (I.Total-I.BaseIcms)" + Chr(13)
        SQL = SQL + "                    ELSE 0" + Chr(13)
        SQL = SQL + "               END AS ReducaoIcms" + Chr(13)
        SQL = SQL + "               FROM   VendaPedido V," + Chr(13)
        SQL = SQL + "                      VendaPedidoItem I," + Chr(13)
        SQL = SQL + "                      LivSTributaria L" + Chr(13)
        SQL = SQL + "               WHERE V.Registro = I.Registro" + Chr(13)
       'SQL = SQL + "               AND   V.Registro IN ('53033310','01033311')" + Chr(13)
        SQL = SQL + "               AND   V.DataPedido BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
        SQL = SQL + "               AND   I.Cst = L.Codigo" + Chr(13)
        SQL = SQL + "               GROUP BY" + Chr(13)
        SQL = SQL + "               V.Empresa," + Chr(13)
        SQL = SQL + "               I.Registro," + Chr(13)
        SQL = SQL + "               CASE WHEN NVL(I.Fecp,0) = 0" + Chr(13)
        SQL = SQL + "                    THEN I.Icms" + Chr(13)
        SQL = SQL + "                    ELSE I.Icms + 2" + Chr(13)
        SQL = SQL + "               END," + Chr(13)
        SQL = SQL + "               L.Tipo," + Chr(13)
        SQL = SQL + "               I.Ipi," + Chr(13)
        SQL = SQL + "               V.TipoMovimento," + Chr(13)
        SQL = SQL + "               I.Cfop," + Chr(13)
        SQL = SQL + "               LPAD (I.Decreto,4,'0') ," + Chr(13)
        SQL = SQL + "               I.Cst" + Chr(13)
        SQL = SQL + "      ) Vi," + Chr(13)
        SQL = SQL + "      LivCadEmpresa  E" + Chr(13)
        SQL = SQL + " WHERE Vi.Empresa = E.Codigo" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If ChkEcf.Value = 1 Then
            '********************************************************************************************************************
            'CFOP 5102 E 6102 QUE TRANSFORAMARA EM 5929
            '********************************************************************************************************************
            SQL = " SELECT Count(*)  " + Chr(13)
            SQL = SQL + " FROM VendaPedido," + Chr(13)
            SQL = SQL + " " + "T" + UsuarioCodigo + "_VendaPedidoFiscaisRel VendaPedidoFiscais," + Chr(13)
            SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
            SQL = SQL + " Cep," + Chr(13)
            SQL = SQL + " CadTipoMovimento " + Chr(13)
            SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
            SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
            SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
            SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
            SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaPedidoFiscais.Cfop") + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " AND  VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND  VendaPedido.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND  VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
            SQL = SQL + " AND  SUBSTR(VendaPedido.Cfop,2,3) IN ('101','102')" + Chr(13)
            SQL = SQL + " AND  SUBSTR(VendaPedido.Cfop,2,3) <> '929'" + Chr(13)
            SQL = SQL + " AND  CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + " AND  CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            SQL = SQL + " AND  CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '****************************************************************************************************************
                Termometro.Visible = True
                Termometro.Min = 0
                Termometro.Value = 0
                Termometro.Max = TblCons(0) + 1
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " VendaPedido.Registro," + Chr(13)
                SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
                SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
                SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
                SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
                SQL = SQL + " VendaPedido.Nota," + Chr(13)
                SQL = SQL + " VendaPedido.Serie," + Chr(13)
                SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
                SQL = SQL + " VendaPedido.Cfop," + Chr(13)
                SQL = SQL + " VendaPedido.TipoMovimento AS TipoMovimento," + Chr(13)
                SQL = SQL + " NVL(CadTipoMovimento.Decreto,'0000') AS Decreto," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil AS Contabil " + " ," + Chr(13)
                SQL = SQL + " " + MSqlStr("0") + " AS IcmsBase," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsImposto," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS Aliquota," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsIsento," + Chr(13)
                SQL = SQL + " VendaPedido.ValorContabil AS IcmsOutras," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IcmsSt," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiBase," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiImposto," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiCredito," + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiIsento, " + Chr(13)
                SQL = SQL + " " + MSqlNum("0") + " AS IpiOutras, " + Chr(13)
                SQL = SQL + " Cep.UF AS UF  " + Chr(13)
                SQL = SQL + " FROM VendaPedido," + Chr(13)
                SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
                SQL = SQL + " Cep, CadTipoMovimento " + Chr(13)
                SQL = SQL + " WHERE Destinatario.Cep = Cep.Codigo " + Chr(13)
                SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
                SQL = SQL + " AND   VendaPedido.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
                '********************************************************************************************************************
                SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
                SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaPedidoFiscais.Cfop") + Chr(13)
                '********************************************************************************************************************
                SQL = SQL + " AND  VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
                SQL = SQL + " AND  VendaPedido.Nota IS NOT NULL" + Chr(13)
                SQL = SQL + " AND  VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
                SQL = SQL + " AND  SUBSTR(VendaPedido.Cfop,2,3) IN ('101','102')" + Chr(13)
                SQL = SQL + " AND  SUBSTR(VendaPedido.Cfop,2,3) <> '929'" + Chr(13)
                SQL = SQL + " AND  CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
                SQL = SQL + " AND  CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
                SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
                Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                TblConsVendaPedido.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsVendaPedido.EOF)
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************************************
                    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaTmp (" + Chr(13)
                    SQL = SQL + " Registro, " + Chr(13)
                    SQL = SQL + " Empresa, " + Chr(13)
                    SQL = SQL + " Usuario, " + Chr(13)
                    SQL = SQL + " RegFiscal, " + Chr(13)
                    SQL = SQL + " DataEmissao, " + Chr(13)
                    SQL = SQL + " Especie, " + Chr(13)
                    SQL = SQL + " NumeracaoInicial, " + Chr(13)
                    SQL = SQL + " NumeracaoFinal, " + Chr(13)
                    SQL = SQL + " Serie, " + Chr(13)
                    SQL = SQL + " SubSerie, " + Chr(13)
                    SQL = SQL + " Destinatario, " + Chr(13)
                    SQL = SQL + " TipoMovimento, " + Chr(13)
                    SQL = SQL + " Decreto, " + Chr(13)
                    SQL = SQL + " NaturezaDip, " + Chr(13)
                    SQL = SQL + " Cfop, " + Chr(13)
                    SQL = SQL + " Ciopi, " + Chr(13)
                    SQL = SQL + " Referencia, " + Chr(13)
                    SQL = SQL + " UF, " + Chr(13)
                    SQL = SQL + " ValorContabil, " + Chr(13)
                    SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                    SQL = SQL + " AliquotaIcms, " + Chr(13)
                    SQL = SQL + " ImpostoIcms, " + Chr(13)
                    SQL = SQL + " IsentasIcms, " + Chr(13)
                    SQL = SQL + " OutrasIcms, " + Chr(13)
                    SQL = SQL + " IcmsST, " + Chr(13)
                    SQL = SQL + " Complemento, " + Chr(13)
                    SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                    SQL = SQL + " AliquotaIpi, " + Chr(13)
                    SQL = SQL + " ImpostoIpi, " + Chr(13)
                    SQL = SQL + " IsentasIpi, " + Chr(13)
                    SQL = SQL + " OutrasIpi, " + Chr(13)
                    SQL = SQL + " Observacao) " + Chr(13)
                    SQL = SQL + " VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                   'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                    MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                    SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEmissao
                                              
                    If TblConsVendaPedido("Serie") <> "CT" Then
                       SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                          'Especie
                    Else
                       SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                          'Especie
                    End If
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                    If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                        If TblConsVendaPedido("Serie") <> "CT" Then
                           SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)               'Serie
                        Else
                           SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                      'Serie
                        End If
                    Else
                        SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                    End If
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                               'SubSerie
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                    SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                    SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                    SQL = SQL + MSqlStr(Left(TblConsVendaPedido("Cfop"), 1) + "929") + ", " + Chr(13)      'Cfop
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                    SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                   'ValorContabil
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)                   'BaseCalculoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)                   'AliquotaIcms
                    SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + ", " + Chr(13)   'ImpostoIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)                 'IsentasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)                 'OutrasIcms
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)                     'IcmsST
                    COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                    SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                      'Complemento
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)                    'BaseCalculoIpi
                    If TblConsVendaPedido("IpiBase") <> 0 Then
                        AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                    Else
                        AliquotaIpi = 0
                    End If
                    SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                      'AliquotaIpi
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + ", " + Chr(13)                 'ImpostoIpi
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)                  'IsentasIpi
                    SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)                  'OutrasIpi
                    If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                        SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                      'Observacao
                    Else
                        SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                          'Observacao
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVendaPedido.MoveNext
                Wend
                Termometro.Value = Termometro.Max
                Set TblConsVendaPedido = Nothing
            End If
        End If
        '************************************************************************************************************************
        'CFOP DIFERENTES DE 5102 E 6102
        '************************************************************************************************************************
        SQL = " SELECT Count(*)  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " VendaPedido," + Chr(13)
        SQL = SQL + " " + "T" + UsuarioCodigo + "_VendaPedidoFiscaisRel VendaPedidoFiscais," + Chr(13)
        SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
        SQL = SQL + " Cep," + Chr(13)
        SQL = SQL + " CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
        SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
        SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
        SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaPedidoFiscais.Cfop") + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + " AND  VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
        SQL = SQL + " AND  VendaPedido.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND  VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND  SUBSTR(VendaPedidoFiscais.Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
        SQL = SQL + " AND  CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
        SQL = SQL + " AND  CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
            '********************************************************************************************************************
            Termometro.Visible = True
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = TblCons(0) + 1
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " VendaPedido.Registro," + Chr(13)
            SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
            SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
            SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
            SQL = SQL + " VendaPedido.Nota," + Chr(13)
            SQL = SQL + " VendaPedido.Serie," + Chr(13)
            SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
            SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cfop," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.TipoMovimento," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Decreto," + Chr(13)
            '------------------------------------------------------
            '          DECODE PARA COMPLEMENTO DE ICMS
            '------------------------------------------------------
            'SQL = SQL + " DECODE(VendaPedido.SituacaoDocFiscal,'06', 0, VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito + VendaPedidoFiscais.IcmsSt) As Contabil," + Chr(13)
            SQL = SQL + " Case" + Chr(13)
            SQL = SQL + "   When (Vendapedido.SituacaoDocFiscal = '06' AND VendapedidoFiscais.IpiCredito > 0) Then" + Chr(13)
            SQL = SQL + "     VendaPedidoFiscais.IpiCredito" + Chr(13)
            SQL = SQL + "   When (Vendapedido.SituacaoDocFiscal = '06' AND VendapedidoFiscais.IcmsImposto > 0) Then" + Chr(13)
            SQL = SQL + "     0" + Chr(13)
            SQL = SQL + "   Else" + Chr(13)
            SQL = SQL + "       VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito + VendaPedidoFiscais.IcmsSt" + Chr(13)
            SQL = SQL + " End As Contabil," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsBase," + Chr(13)
            '------------------------------------------------------
            '          DECODE PARA COMPLEMENTO DE ICMS
            '------------------------------------------------------
           'SQL = SQL + " DECODE(VendaPedido.ValorContabil, 0, VendaPedido.Icms, VendaPedidoFiscais.IcmsImposto) As IcmsImposto," + Chr(13)
            SQL = SQL + " DECODE(VendaPedido.SituacaoDocFiscal,'06', VendaPedido.Icms, VendaPedidoFiscais.IcmsImposto) As IcmsImposto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Aliquota," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsIsento," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsOutras," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IcmsSt," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiBase," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiImposto," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiCredito," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiIsento, " + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.IpiOutras, " + Chr(13)
            SQL = SQL + " Cep.UF AS UF , " + Chr(13)
            SQL = SQL + " VendaPedido.Observacao AS Observacao," + Chr(13)
            SQL = SQL + " VendaPedido.InfComplementar AS InfComplementar," + Chr(13)
            SQL = SQL + " VendaPedidoFiscais.Cst, " + Chr(13)
            SQL = SQL + " (SELECT NVL(SUM(ValorIcmsDiferido),0) FROM VendaPedidoItem WHERE Registro = VendaPedidoFiscais.Registro And Cfop = VendaPedidoFiscais.Cfop And Cst = VendaPedidoFiscais.Cst And Icms = VendaPedidoFiscais.Aliquota) As Diferimento," + Chr(13)
            SQL = SQL + " (SELECT NVL(SUM(Fecp             ),0) FROM VendaPedidoItem WHERE Registro = VendaPedidoFiscais.Registro And Cfop = VendaPedidoFiscais.Cfop And Cst = VendaPedidoFiscais.Cst And Icms = VendaPedidoFiscais.Aliquota) As Fecp, " + Chr(13)
            SQL = SQL + " (SELECT NVL(SUM(Total            ),0) FROM VendaPedidoItem WHERE Registro = VendaPedidoFiscais.Registro And Cfop = VendaPedidoFiscais.Cfop And Cst = VendaPedidoFiscais.Cst And Icms = VendaPedidoFiscais.Aliquota) As TotalItem" + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaPedido," + Chr(13)
            SQL = SQL + " " + "T" + UsuarioCodigo + "_VendaPedidoFiscaisRel VendaPedidoFiscais," + Chr(13)
            SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
            SQL = SQL + " Cep," + Chr(13)
            SQL = SQL + " CadTipoMovimento " + Chr(13)
            SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
            SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
            SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
            SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
            SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaPedidoFiscais.Cfop") + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " AND   VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
            SQL = SQL + " AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
            SQL = SQL + " AND   SUBSTR(VendaPedidoFiscais.Cfop,2,3) <> " + MSqlStr("929") + Chr(13)
            SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + " AND   CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
            Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            TblConsVendaPedido.MoveFirst
            '********************************************************************************************************************
            Ac = ""
            While Not (TblConsVendaPedido.EOF)
                '****************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************************************************************
                VrIcmsSt = 0
                '****************************************************************************************************************
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaTmp (" + Chr(13)
                SQL = SQL + " Registro, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + " Usuario, " + Chr(13)
                SQL = SQL + " RegFiscal, " + Chr(13)
                SQL = SQL + " DataEmissao, " + Chr(13)
                SQL = SQL + " Especie, " + Chr(13)
                SQL = SQL + " NumeracaoInicial, " + Chr(13)
                SQL = SQL + " NumeracaoFinal, " + Chr(13)
                SQL = SQL + " Serie, " + Chr(13)
                SQL = SQL + " SubSerie, " + Chr(13)
                SQL = SQL + " Destinatario, " + Chr(13)
                SQL = SQL + " TipoMovimento, " + Chr(13)
                SQL = SQL + " Decreto, " + Chr(13)
                SQL = SQL + " NaturezaDip, " + Chr(13)
                SQL = SQL + " Cfop, " + Chr(13)
                SQL = SQL + " Ciopi, " + Chr(13)
                SQL = SQL + " Referencia, " + Chr(13)
                SQL = SQL + " UF, " + Chr(13)
                SQL = SQL + " ValorContabil, " + Chr(13)
                SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                SQL = SQL + " AliquotaIcms, " + Chr(13)
                SQL = SQL + " ImpostoIcms, " + Chr(13)
                SQL = SQL + " IsentasIcms, " + Chr(13)
                SQL = SQL + " OutrasIcms, " + Chr(13)
                SQL = SQL + " IcmsST, " + Chr(13)
                SQL = SQL + " VrIcmsSt, " + Chr(13)
                SQL = SQL + " Complemento, " + Chr(13)
                SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                SQL = SQL + " AliquotaIpi, " + Chr(13)
                SQL = SQL + " ImpostoIpi, " + Chr(13)
                SQL = SQL + " IsentasIpi, " + Chr(13)
                SQL = SQL + " OutrasIpi, " + Chr(13)
                SQL = SQL + " Observacao) " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                   'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
                SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEmissao
                If TblConsVendaPedido("Serie") <> "CT" Then
                   SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                          'Especie
                Else
                   SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                          'Especie
                End If
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                    If TblConsVendaPedido("Serie") <> "CT" Then
                       SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)               'Serie
                    Else
                       SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                      'Serie
                    End If
                Else
                    SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                End If
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'SubSerie
                SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                       'Cfop
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                If Right(TblConsVendaPedido("Cst"), 2) = "51" And TblConsVendaPedido("Diferimento") > 0 And Right(TblConsVendaPedido("Cfop"), 3) = "202" Then
                    vContabil = TblConsVendaPedido("TotalItem")
                Else
                    vContabil = TblConsVendaPedido("Contabil")
                End If
                SQL = SQL + MSqlNum(vContabil) + ", " + Chr(13)                                        'ValorContabil
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)                   'BaseCalculoIcms
                '****************************************************************************************************************
                '**************************************** FECP ******************************************************************
                '****************************************************************************************************************
               'If MVal(TblConsVendaPedido("Fecp")) <> 0 Then
               '   SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota") + 2) + ", " + Chr(13)                 'AliquotaIcms
               '   SQL = SQL + MSqlNum(Int((TblConsVendaPedido("IcmsImposto") + MVal(TblConsVendaPedido("Fecp"))) * 100 + 0.5) / 100) + ", " + Chr(13)   'ImpostoIcms
               'Else
                   SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)                   'AliquotaIcms
                   SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + ", " + Chr(13)    'ImpostoIcms
               'End If
                '****************************************************************************************************************
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)                 'IsentasIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)                 'OutrasIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)                     'IcmsST
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)                     'VrIcmsSt
               'SQL = SQL + MSqlNum(VrIcmsSt) + ", " + Chr(13)                                         'VrIcmsSt
                COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                      'Complemento
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)                    'BaseCalculoIpi
                If TblConsVendaPedido("IpiBase") <> 0 Then
                    AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                Else
                    AliquotaIpi = 0
                End If
                SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                      'AliquotaIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + ", " + Chr(13)                 'ImpostoIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)                  'IsentasIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)                   'OutrasIpi
                If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                    SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                       'Observacao
                Else
                    If Right(TblConsVendaPedido("Cfop"), 3) = "929" Then
                        ObsOk = ""
                        ObsTxt = Replace(TblConsVendaPedido("Observacao"), ".2o.ART.135-RICMS", "")
                        For A = 44 To Len(ObsTxt) Step 21
                            ObsTmp = Trim(Mid(ObsTxt, A, 6))
                            If Len(ObsTmp) = 6 And MVal(ObsTmp) <> 0 Then ObsOk = ObsOk + ObsTmp + " "
                        Next A
                        SQL = SQL + MSqlStr(Left(ObsOk, 255)) + ") " + Chr(13)                                          'Observacao
                    ElseIf ChkInfComp.Value = 1 Then
                        SQL = SQL + MSqlStr(MNull(TblConsVendaPedido("InfComplementar"))) + ") " + Chr(13)
                    Else
                        SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                           'Observacao
                    End If
                End If
                AbreTabela.SqlSELECT (SQL)
                TblConsVendaPedido.MoveNext
            Wend
            Termometro.Value = Termometro.Max
            Set TblConsVendaPedido = Nothing
        End If
        'CHAMA FUNÇÃO PARA INUT, CANC E DENEG
        Call NotaInutCancDeng
        BlocoX929
    End If
    If OptEcf(1).Value = True Or OptEcf(2).Value = True Then
        '************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisRel"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisRel AS " + Chr(13)
        SQL = SQL + "  SELECT" + Chr(13)
        SQL = SQL + "  Vi.Registro," + Chr(13)
        SQL = SQL + "  Vi.Aliquota," + Chr(13)
        SQL = SQL + "  CASE WHEN Vi.Aliquota<>0" + Chr(13)
        SQL = SQL + "       THEN Vi.IcmsBase" + Chr(13)
        SQL = SQL + "       ELSE 0" + Chr(13)
        SQL = SQL + "  END AS IcmsBase," + Chr(13)
        SQL = SQL + "  Vi.IcmsSt," + Chr(13)
        SQL = SQL + "  Vi.IcmsIsento," + Chr(13)
        SQL = SQL + "  Vi.IcmsOutras," + Chr(13)
        SQL = SQL + "  Vi.IpiBase," + Chr(13)
        SQL = SQL + "  Vi.IpiIsento," + Chr(13)
        SQL = SQL + "  Vi.IpiOutras," + Chr(13)
        SQL = SQL + "  Vi.IpiCredito," + Chr(13)
        SQL = SQL + "  Vi.TipoMovimento," + Chr(13)
        SQL = SQL + "  Vi.Cfop," + Chr(13)
        SQL = SQL + "  Vi.Decreto," + Chr(13)
        SQL = SQL + "  Vi.IcmsImposto," + Chr(13)
        SQL = SQL + "  Vi.IpiImposto," + Chr(13)
        SQL = SQL + "  Vi.PisBase," + Chr(13)
        SQL = SQL + "  Vi.Pis," + Chr(13)
        SQL = SQL + "  Vi.CofinsBase," + Chr(13)
        SQL = SQL + "  Vi.Cofins," + Chr(13)
        SQL = SQL + "  Vi.Cst," + Chr(13)
        SQL = SQL + "  Vi.ReducaoIcms," + Chr(13)
        SQL = SQL + "  CASE WHEN E.RegTrib = '04'" + Chr(13)
        SQL = SQL + "       THEN Vi.Aliquota" + Chr(13)
        SQL = SQL + "       ELSE 0" + Chr(13)
        SQL = SQL + "  END AS  AliquotasImples," + Chr(13)
        SQL = SQL + "  CASE WHEN E.RegTrib = '04'" + Chr(13)
        SQL = SQL + "       THEN Vi.IcmsBase" + Chr(13)
        SQL = SQL + "       ELSE 0" + Chr(13)
        SQL = SQL + "  END AS  IcmsBaseSimples," + Chr(13)
        SQL = SQL + "  CASE WHEN E.RegTrib = '04'" + Chr(13)
        SQL = SQL + "       THEN Vi.IcmsBase" + Chr(13)
        SQL = SQL + "       ELSE 0" + Chr(13)
        SQL = SQL + "  END AS  IcmsImpostoSimples" + Chr(13)
        SQL = SQL + "  FROM" + Chr(13)
        SQL = SQL + "       (" + Chr(13)
        SQL = SQL + "        SELECT" + Chr(13)
        SQL = SQL + "                V.Empresa," + Chr(13)
        SQL = SQL + "                I.Registro," + Chr(13)
        SQL = SQL + "                CASE WHEN NVL(I.Valor_Fcp,0) = 0" + Chr(13)
        SQL = SQL + "                     THEN I.Aliquota" + Chr(13)
        SQL = SQL + "                     ELSE I.Aliquota + 2" + Chr(13)
        SQL = SQL + "                END  Aliquota," + Chr(13)
        SQL = SQL + "                SUM (I.BaseIcms) AS IcmsBase," + Chr(13)
        SQL = SQL + "                0 AS IcmsSt," + Chr(13)
        SQL = SQL + "                CASE WHEN SUBSTR(I.Cst,2) = '20' AND I.Reducao > 0 THEN SUM(I.Isento)" + Chr(13)
        SQL = SQL + "                     WHEN L.Tipo = 'IS' THEN SUM (I.Total)" + Chr(13)
        SQL = SQL + "                     ELSE 0" + Chr(13)
        SQL = SQL + "                END AS IcmsIsento," + Chr(13)
        SQL = SQL + "                CASE WHEN L.Tipo  IN ('OU','ST')" + Chr(13)
        SQL = SQL + "                     THEN SUM (I.Total)" + Chr(13)
        SQL = SQL + "                     ELSE 0" + Chr(13)
        SQL = SQL + "                END AS IcmsOutras," + Chr(13)
        SQL = SQL + "                0 AS IpiBase," + Chr(13)
        SQL = SQL + "                0 AS IpiIsento," + Chr(13)
        SQL = SQL + "                0 AS IpiOutras," + Chr(13)
        SQL = SQL + "                0 AS IpiCredito," + Chr(13)
        SQL = SQL + "                '001' AS TipoMovimento," + Chr(13)
        SQL = SQL + "                I.Cfop," + Chr(13)
        SQL = SQL + "                '0000' AS Decreto," + Chr(13)
        SQL = SQL + "                SUM(" + Chr(13)
        SQL = SQL + "                    CASE WHEN NVL(I.Valor_Fcp,0) = 0" + Chr(13)
        SQL = SQL + "                         THEN I.ValorIcms " + Chr(13)
        SQL = SQL + "                         ELSE I.ValorIcms+NVL(I.Valor_Fcp,0) " + Chr(13)
        SQL = SQL + "                    END" + Chr(13)
        SQL = SQL + "                   ) AS IcmsImposto , " + Chr(13)
        SQL = SQL + "                0 AS IpiImposto," + Chr(13)
        SQL = SQL + "                SUM (I.PisBase) AS PisBase," + Chr(13)
        SQL = SQL + "                SUM (I.Pis) AS Pis," + Chr(13)
        SQL = SQL + "                SUM (I.CofinsBase) AS CofinsBase," + Chr(13)
        SQL = SQL + "                SUM (I.Cofins) AS Cofins," + Chr(13)
        SQL = SQL + "                I.Cst," + Chr(13)
        SQL = SQL + "                CASE WHEN SUBSTR (I.Cst,2,2) IN ('20','70')" + Chr(13)
        SQL = SQL + "                     THEN SUM (I.Total-I.BaseIcms)" + Chr(13)
        SQL = SQL + "                     ELSE 0" + Chr(13)
        SQL = SQL + "                END AS ReducaoIcms" + Chr(13)
        SQL = SQL + "                FROM   VendaEcf V," + Chr(13)
        SQL = SQL + "                       VendaEcfCupomItem I," + Chr(13)
        SQL = SQL + "                       LivSTributaria L" + Chr(13)
        SQL = SQL + "                WHERE V.Registro = I.Registro" + Chr(13)
       'SQL = SQL + "                AND   V.Registro IN ('01116749')" + Chr(13)
        SQL = SQL + "                AND   V.Data BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
        SQL = SQL + "                AND   I.Cst = L.Codigo" + Chr(13)
        SQL = SQL + "                AND   I.Total > 0" + Chr(13)
        SQL = SQL + "                GROUP BY" + Chr(13)
        SQL = SQL + "                V.Empresa," + Chr(13)
        SQL = SQL + "                I.Registro," + Chr(13)
        SQL = SQL + "                CASE WHEN NVL(I.Valor_Fcp,0) = 0" + Chr(13)
        SQL = SQL + "                     THEN I.Aliquota" + Chr(13)
        SQL = SQL + "                     ELSE I.Aliquota + 2" + Chr(13)
        SQL = SQL + "                END," + Chr(13)
        SQL = SQL + "                L.Tipo," + Chr(13)
        SQL = SQL + "                I.Cfop," + Chr(13)
        SQL = SQL + "                I.Cst," + Chr(13)
        SQL = SQL + "                I.Reducao" + Chr(13)
        SQL = SQL + "       ) Vi," + Chr(13)
        SQL = SQL + "       LivCadEmpresa  E" + Chr(13)
        SQL = SQL + "  WHERE Vi.Empresa = E.Codigo" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            '********************************************************************************************************************
            'ECFS
            '********************************************************************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Termometro.Visible = False
            Me.Caption = "Totalizando Ecfs"
            DoEvents
            '********************************************************************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
            SQL = SQL + " ("
            SQL = SQL + " ECF          VARCHAR2(3),"
            SQL = SQL + " DATA         DATE,"
            SQL = SQL + " INICIAL      NUMBER(30,4),"
            SQL = SQL + " CONTABIL     NUMBER(30,4),"
            SQL = SQL + " ACUMULADO    NUMBER(30,4))"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " SELECT *  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " LivEcfSaldo " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            MascTip = "##/##/####": MascCpo = "01/" + Format(TxtDatMin, "MM/YYYY"): Mascara
            SQL = SQL + " Data BETWEEN " + MascRetSql + " AND " + DatMax
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '************************************************************************************************************
                    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
                    SQL = SQL + " (ECF,DATA,INICIAL,CONTABIL,ACUMULADO)"
                    SQL = SQL + " VALUES ("
                    SQL = SQL + MSqlStr(TblCons("Ecf")) + ","
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + MascRetSql + ","
                    SQL = SQL + MSqlNum(TblCons("Saldo")) + ","
                    SQL = SQL + MSqlNum("0") + ","
                    SQL = SQL + MSqlNum("0") + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            SQL = " SELECT Ecf, Data, Sum(ValorContabil) AS Contabil ,Sum(Cancelado) AS Cancelado " + Chr(13)
            SQL = SQL + " FROM  VendaEcf " + Chr(13)
            SQL = SQL + " WHERE CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaEcf.Empresa") + Chr(13)
            '********************************************************************************************************************
            MascTip = "##/##/####": MascCpo = "01/" + Format(TxtDatMin, "MM/YYYY"): Mascara
            SQL = SQL + " AND   Data BETWEEN " + MascRetSql + " AND " + DatMax
            SQL = SQL + " AND   Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_VendaEcfFiscaisRel)"
            SQL = SQL + " GROUP BY Ecf, Data " + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Me.Caption = "Totalizando Ecfs :   ECF:" + TblCons("Ecf") + "   DATA:" + CStr(Format(TblCons("Data"), "DD/MM/YY"))
                    '************************************************************************************************************
                    TotContabil = MVal(TblCons("Contabil")) + MVal(TblCons("Cancelado"))
                    SQL = "SELECT  * FROM " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp "
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + " WHERE Data = " + MascRetSql
                    SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
                    If TblConsSdo.EOF Then
                        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
                        SQL = SQL + " (ECF,DATA,INICIAL,CONTABIL,ACUMULADO)"
                        SQL = SQL + " VALUES ("
                        SQL = SQL + MSqlStr(TblCons("Ecf")) + ","
                        MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                        SQL = SQL + MascRetSql + ","
                        SQL = SQL + MSqlNum("0") + ","
                        SQL = SQL + MSqlNum(TotContabil) + ","
                        SQL = SQL + MSqlNum("0") + ")"
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                        SQL = SQL + " Contabil = " + MSqlNum(TotContabil)
                        MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                        SQL = SQL + " WHERE Data = " + MascRetSql
                        SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblConsSdo = Nothing
                    '************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            Dim SdoEcf As Double
            '********************************************************************************************************************
            SQL = "SELECT  * FROM " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp ORDER BY Ecf,Data"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Me.Caption = "Ajustando Saldos Ecfs :   ECF:" + TblCons("Ecf") + "   DATA:" + CStr(Format(TblCons("Data"), "DD/MM/YY"))
                    SQL = "SELECT  * FROM LivEcfSaldo "
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + " WHERE Data = " + MascRetSql
                    SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                    SQL = SQL + " AND Empresa= " + MSqlStr(TblWorkEmp("Empresa"))
                    Set TblConsZera = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsZera.EOF) Then
                        SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                        SQL = SQL + " Acumulado = Inicial + Contabil "
                        MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                        SQL = SQL + " WHERE Data = " + MascRetSql
                        SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        If TblCons("Inicial") = 0 Then
                            SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                            SQL = SQL + " Inicial = " + MSqlNum(SdoEcf) + ","
                            SQL = SQL + " Acumulado = " + MSqlNum(SdoEcf) + " + " + MSqlNum(TblCons("Contabil"))
                            MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                            SQL = SQL + " WHERE Data = " + MascRetSql
                            SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                            AbreTabela.SqlSELECT (SQL)
                        Else
                            SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                            SQL = SQL + " Acumulado = Inicial + Contabil "
                            MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                            SQL = SQL + " WHERE Data = " + MascRetSql
                            SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    SQL = "SELECT  Acumulado FROM " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp "
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + " WHERE Data = " + MascRetSql
                    SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                    Set TblConsAcu = AbreTabela.SqlSELECT(SQL)
                    SdoEcf = TblConsAcu("Acumulado")
                    Set TblConsAcu = Nothing
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            Me.Caption = "Gerando Arquivo do Livros Fiscal ..."
            '********************************************************************************************************************
            SQL = "SELECT  Cnpj,Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CnpjEmp = TblCons("Cnpj")
            SQL = "SELECT  UF FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
            Set TblConsCep = AbreTabela.SqlSELECT(SQL)
            UF = TblConsCep("UF")
            Set TblConsCep = Nothing
            '********************************************************************************************************************
            SQL = "SELECT Codigo FROM " + TabelaDestinatario + " WHERE CnpjCpf = " + MSqlStr(CnpjEmp)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Destinatario = TblCons("Codigo")
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT Count(*)  " + Chr(13)
            SQL = SQL + " FROM  VendaEcf " + Chr(13)
            SQL = SQL + " WHERE CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaEcf.Empresa") + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " AND   Data BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND   Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_VendaEcfFiscaisRel)"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '****************************************************************************************************************
                Termometro.Visible = True
                Termometro.Min = 0
                Termometro.Value = 0
                Termometro.Max = TblCons(0) + 1
                '****************************************************************************************************************
                SQL = " SELECT *  " + Chr(13)
                SQL = SQL + " FROM  VendaEcf " + Chr(13)
                SQL = SQL + " WHERE CanceladoOk IS NULL" + Chr(13)
                SQL = SQL + " AND   GerencialOk IS NULL" + Chr(13)
                '********************************************************************************************************************
                SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaEcf.Empresa") + Chr(13)
                '********************************************************************************************************************
                SQL = SQL + " AND   Data BETWEEN " + DatMin + " AND " + DatMax
                SQL = SQL + " AND   Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_VendaEcfFiscaisRel)"
                SQL = SQL + " ORDER BY Data, Ecf, Inicial " + Chr(13)
                Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                TblConsVendaEcf.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsVendaEcf.EOF)
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************************************
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " Aliquota , " + Chr(13)
                    SQL = SQL + " IcmsBase + IcmsIsento + IcmsOutras  + IpiCredito AS Contabil " + " ," + Chr(13)
                    SQL = SQL + " IcmsBase , " + Chr(13)
                    SQL = SQL + " IcmsImposto , " + Chr(13)
                    SQL = SQL + " IcmsSt , " + Chr(13)
                    SQL = SQL + " IcmsIsento , " + Chr(13)
                    SQL = SQL + " IcmsOutras , " + Chr(13)
                    SQL = SQL + " IpiBase , " + Chr(13)
                    SQL = SQL + " IpiImposto , " + Chr(13)
                    SQL = SQL + " IpiIsento , " + Chr(13)
                    SQL = SQL + " IpiOutras , " + Chr(13)
                    SQL = SQL + " IpiCredito , " + Chr(13)
                    SQL = SQL + " TipoMovimento , " + Chr(13)
                    SQL = SQL + " Decreto , " + Chr(13)
                    SQL = SQL + " Cfop   ," + Chr(13)
                    SQL = SQL + " (SELECT NVL(SUM(Valor_Fcp),0) FROM VendaEcfCupomItem WHERE Registro = VendaEcfFiscais.Registro And Cfop = VendaEcfFiscais.Cfop And Cst = VendaEcfFiscais.Cst And Aliquota = VendaEcfFiscais.Aliquota) As Fecp " + Chr(13)
                    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_VendaEcfFiscaisRel VendaEcfFiscais" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsVendaEcf("Registro")) + Chr(13)
                    Set TblConsVendaEcfFiscais = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsVendaEcfFiscais.EOF) Then
                        TblConsVendaEcfFiscais.MoveFirst
                        '********************************************************************************************************
                        AcDia = ""
                        '********************************************************************************************************
                        While Not (TblConsVendaEcfFiscais.EOF)
                            If Val(TblConsVendaEcfFiscais("Cfop")) >= 5000 Then
                                '************************************************************************************************
                                SQL = " SELECT Cfop ,LivrosIcms , LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento"))
                                Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                                Ok = True
                                If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                                If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                                    If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                                End If
                                If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                                '************************************************************************************************
                                If Ok = True Then
                                    '********************************************************************************************
                                    If AcDia <> TblConsVendaEcf("Ecf") + CStr(TblConsVendaEcf("Data")) Then
                                        SQL = " SELECT Inicial  " + Chr(13)
                                        SQL = SQL + " FROM " + Chr(13)
                                        SQL = SQL + " " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp" + Chr(13)
                                        SQL = SQL + " WHERE " + Chr(13)
                                        SQL = SQL + " Ecf = " + MSqlStr(TblConsVendaEcf("Ecf")) + Chr(13)
                                        SQL = SQL + " AND " + Chr(13)
                                        MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                                        SQL = SQL + " Data = " + MascRetSql
                                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                                        If Not (TblCons.EOF) Then Acumulado = TblCons("Inicial")
                                        Set TblCons = Nothing
                                        AcDia = TblConsVendaEcf("Ecf") + CStr(TblConsVendaEcf("Data"))
                                    End If
                                    '********************************************************************************************
                                    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaTmp (" + Chr(13)
                                    SQL = SQL + " Registro, " + Chr(13)
                                    SQL = SQL + " Empresa, " + Chr(13)
                                    SQL = SQL + " Usuario, " + Chr(13)
                                    SQL = SQL + " RegFiscal, " + Chr(13)
                                    SQL = SQL + " DataEmissao, " + Chr(13)
                                    SQL = SQL + " Especie, " + Chr(13)
                                    SQL = SQL + " NumeracaoInicial, " + Chr(13)
                                    SQL = SQL + " NumeracaoFinal, " + Chr(13)
                                    SQL = SQL + " Serie, " + Chr(13)
                                    SQL = SQL + " SubSerie, " + Chr(13)
                                    SQL = SQL + " Destinatario, " + Chr(13)
                                    SQL = SQL + " TipoMovimento, " + Chr(13)
                                    SQL = SQL + " Decreto, " + Chr(13)
                                    SQL = SQL + " NaturezaDip, " + Chr(13)
                                    SQL = SQL + " Cfop, " + Chr(13)
                                    SQL = SQL + " Ciopi, " + Chr(13)
                                    SQL = SQL + " Referencia, " + Chr(13)
                                    SQL = SQL + " UF, " + Chr(13)
                                    SQL = SQL + " ValorContabil, " + Chr(13)
                                    SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                                    SQL = SQL + " AliquotaIcms, " + Chr(13)
                                    SQL = SQL + " ImpostoIcms, " + Chr(13)
                                    SQL = SQL + " IsentasIcms, " + Chr(13)
                                    SQL = SQL + " OutrasIcms, " + Chr(13)
                                    SQL = SQL + " IcmsST, " + Chr(13)
                                    SQL = SQL + " Complemento, " + Chr(13)
                                    SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                                    SQL = SQL + " AliquotaIpi, " + Chr(13)
                                    SQL = SQL + " ImpostoIpi, " + Chr(13)
                                    SQL = SQL + " IsentasIpi, " + Chr(13)
                                    SQL = SQL + " OutrasIpi, " + Chr(13)
                                    SQL = SQL + " Observacao) " + Chr(13)
                                    SQL = SQL + " VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Registro")) + ", " + Chr(13)                   'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                         'Empresa
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                                    MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                                    SQL = SQL + MascRetSql + ", " + Chr(13)                                             'DataEmissao
                                    SQL = SQL + MSqlStr("MR") + ", " + Chr(13)                                          'Especie
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Inicial")) + ", " + Chr(13)                     'NumeracaoInicial
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Final")) + ", " + Chr(13)                       'NumeracaoFinal
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                         'Serie
                                    SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                         'SubSerie
                                    SQL = SQL + MSqlStr(Destinatario) + ", " + Chr(13)                                    'Destinatario
                                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento")) + ", " + Chr(13)        'TipoMovimento
                                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Decreto")) + ", " + Chr(13)              'Decreto
                                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'NaturezaDip
                                    SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Cfop")) + ", " + Chr(13)                 'Cfop
                                    SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'Ciopi
                                    Ref = ""
                                    SQL = SQL + MSqlStr(Ref) + ", " + Chr(13)                                             'Referencia
                                    SQL = SQL + MSqlStr(UF) + ", " + Chr(13)                                              'UF
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)      'ValorContabil
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)      'BaseCalculoIcms
                                    '****************************************************************************************************************
                                    '**************************************** FECP ******************************************************************
                                    '****************************************************************************************************************
                                   'If MVal(TblConsVendaEcfFiscais("Fecp")) <> 0 Then
                                   '   SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota") + 2) + ", " + Chr(13)                 'AliquotaIcms
                                   '   SQL = SQL + MSqlNum(Int((TblConsVendaEcfFiscais("IcmsImposto") + MVal(TblConsVendaEcfFiscais("Fecp"))) * 100 + 0.5) / 100) + ", " + Chr(13)   'ImpostoIcms
                                   'Else
                                       SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + ", " + Chr(13)                   'AliquotaIcms
                                       SQL = SQL + MSqlNum(Int(TblConsVendaEcfFiscais("IcmsImposto") * 100 + 0.5) / 100) + ", " + Chr(13)    'ImpostoIcms
                                   'End If
                                    '****************************************************************************************************************
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + ", " + Chr(13)    'IsentasIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + ", " + Chr(13)    'OutrasIcms
                                    SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + ", " + Chr(13)        'IcmsST
                                    COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'Complemento
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'BaseCalculoIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'AliquotaIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'ImpostoIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'IsentasIpi
                                    SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                           'OutrasIpi
                                    '********************************************************************************************
                                    Acumulado = Acumulado + TblConsVendaEcfFiscais("Contabil")
                                    If Acumulado > 0 Then
                                        MascTip = "999.999.99#,##": MascCpo = Acumulado: Mascara
                                           SQL = SQL + MSqlStr("ACUM.DA @W#E$R " + TblConsVendaEcf("Ecf") + " EM " + CStr(Left(Format(TblConsVendaEcf("Data"), "DD/MM"), 5)) + " :" + MascRet + " ") + ") " + Chr(13)       'Observacao
                                    Else
                                        SQL = SQL + MSqlStr(" ") + ") "
                                    End If
                                    '********************************************************************************************
                                    AbreTabela.SqlSELECT (SQL)
                                End If
                            End If
                            TblConsVendaEcfFiscais.MoveNext
                        Wend
                    End If
                    Set TblConsVendaEcfFiscais = Nothing
                    TblConsVendaEcf.MoveNext
                Wend
                Set TblConsVendaEcf = Nothing
            End If
        Else
            '********************************************************************************************************************
            'ECFS
            '********************************************************************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Termometro.Visible = False
            Me.Caption = "Totalizando Ecfs"
            DoEvents
            '********************************************************************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
            SQL = SQL + " ("
            SQL = SQL + " ECF          VARCHAR2(3),"
            SQL = SQL + " DATA         DATE,"
            SQL = SQL + " INICIAL      NUMBER(30,4),"
            SQL = SQL + " CONTABIL     NUMBER(30,4),"
            SQL = SQL + " ACUMULADO    NUMBER(30,4))"
            AbreTabela.SqlSELECT (SQL)
            SQL = " SELECT *  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " LivEcfSaldo " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            MascTip = "##/##/####": MascCpo = "01/" + Format(TxtDatMin, "MM/YYYY"): Mascara
            SQL = SQL + " Data BETWEEN " + MascRetSql + " AND " + DatMax
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '************************************************************************************************************
                    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
                    SQL = SQL + " (ECF,DATA,INICIAL,CONTABIL,ACUMULADO)"
                    SQL = SQL + " VALUES ("
                    SQL = SQL + MSqlStr(TblCons("Ecf")) + ","
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + MascRetSql + ","
                    SQL = SQL + MSqlNum(TblCons("Saldo")) + ","
                    SQL = SQL + MSqlNum("0") + ","
                    SQL = SQL + MSqlNum("0") + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT Ecf, Data, Sum(ValorContabil) AS Contabil ,Sum(Cancelado) AS Cancelado " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcf " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " GerencialOk IS NULL" + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaEcf.Empresa") + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " AND " + Chr(13)
            MascTip = "##/##/####": MascCpo = "01/" + Format(TxtDatMin, "MM/YYYY"): Mascara
            SQL = SQL + " Data BETWEEN " + MascRetSql + " AND " + DatMax
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_VendaEcfFiscaisRel) " + Chr(13)
            SQL = SQL + " GROUP BY Ecf, Data " + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Me.Caption = "Totalizando Ecfs :   ECF:" + TblCons("Ecf") + "   DATA:" + CStr(Format(TblCons("Data"), "DD/MM/YY"))
                    '************************************************************************************************************
                    TotContabil = MVal(TblCons("Contabil")) + MVal(TblCons("Cancelado"))
                    SQL = "SELECT  * FROM " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp "
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + " WHERE Data = " + MascRetSql
                    SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
                    If TblConsSdo.EOF Then
                        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp"
                        SQL = SQL + " (ECF,DATA,INICIAL,CONTABIL,ACUMULADO)"
                        SQL = SQL + " VALUES ("
                        SQL = SQL + MSqlStr(TblCons("Ecf")) + ","
                        MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                        SQL = SQL + MascRetSql + ","
                        SQL = SQL + MSqlNum("0") + ","
                        SQL = SQL + MSqlNum(TotContabil) + ","
                        SQL = SQL + MSqlNum("0") + ")"
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                        SQL = SQL + " Contabil = " + MSqlNum(TotContabil)
                        MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                        SQL = SQL + " WHERE Data = " + MascRetSql
                        SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblConsSdo = Nothing
                    '************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = "SELECT  * FROM " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp ORDER BY Ecf,Data"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Me.Caption = "Ajustando Saldos Ecfs :   ECF:" + TblCons("Ecf") + "   DATA:" + CStr(Format(TblCons("Data"), "DD/MM/YY"))
                    SQL = "SELECT  * FROM LivEcfSaldo "
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + " WHERE Data = " + MascRetSql
                    SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                    SQL = SQL + " AND Empresa= " + MSqlStr(TblWorkEmp("Empresa"))
                    Set TblConsZera = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsZera.EOF) Then
                        SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                        SQL = SQL + " Acumulado = Inicial + Contabil "
                        MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                        SQL = SQL + " WHERE Data = " + MascRetSql
                        SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        If TblCons("Inicial") = 0 Then
                            SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                            SQL = SQL + " Inicial = " + MSqlNum(SdoEcf) + ","
                            SQL = SQL + " Acumulado = " + MSqlNum(SdoEcf) + " + " + MSqlNum(TblCons("Contabil"))
                            MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                            SQL = SQL + " WHERE Data = " + MascRetSql
                            SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                            AbreTabela.SqlSELECT (SQL)
                        Else
                            SQL = "UPDATE " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp SET"
                            SQL = SQL + " Acumulado = Inicial + Contabil "
                            MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                            SQL = SQL + " WHERE Data = " + MascRetSql
                            SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    SQL = "SELECT  Acumulado FROM " + "T" + UsuarioCodigo + "_LivEcfSaldoTmp "
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara
                    SQL = SQL + " WHERE Data = " + MascRetSql
                    SQL = SQL + " AND Ecf = " + MSqlStr(TblCons("Ecf"))
                    Set TblConsAcu = AbreTabela.SqlSELECT(SQL)
                    SdoEcf = TblConsAcu("Acumulado")
                    Set TblConsAcu = Nothing
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            Me.Caption = "Gerando Arquivo do Livros Fiscal ..."
            '********************************************************************************************************************
            SQL = "SELECT  Cnpj,Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CnpjEmp = TblCons("Cnpj")
            SQL = "SELECT  UF FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
            Set TblConsCep = AbreTabela.SqlSELECT(SQL)
            UF = TblConsCep("UF")
            Set TblConsCep = Nothing
            '********************************************************************************************************************
            SQL = "SELECT Codigo FROM " + TabelaDestinatario + " WHERE CnpjCpf = " + MSqlStr(CnpjEmp)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Destinatario = TblCons("Codigo")
            Else
                Destinatario = "00000-0"
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
            SQL = SQL + " AS " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " " + MSqlStr("00000000") + " AS Registro ," + Chr(13)
            SQL = SQL + " " + MSqlStr("000000") + " AS Inicial ," + Chr(13)
            SQL = SQL + " " + MSqlStr("999999") + " AS Final ," + Chr(13)
            SQL = SQL + " VendaEcf.Empresa AS Empresa ," + Chr(13)
            SQL = SQL + " VendaEcf.Ecf AS Ecf ," + Chr(13)
            SQL = SQL + " VendaEcf.Data AS Data ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Aliquota AS Aliquota," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.TipoMovimento AS TipoMovimento ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Cfop AS Cfop," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Decreto AS Decreto ,  " + Chr(13)
            SQL = SQL + " SUM(IcmsBase + IcmsIsento + IcmsOutras  + IpiCredito) AS Contabil " + " ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsBase) AS IcmsBase ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsST) AS IcmsST ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsIsento) AS IcmsIsento ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsOutras) AS IcmsOutras ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiBase) AS IpiBase ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiIsento) AS IpiIsento ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiOutras) AS IpiOutras ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiCredito) AS IpiCredito ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IcmsImposto) AS IcmsImposto ," + Chr(13)
            SQL = SQL + " SUM(VendaEcfFiscais.IpiImposto) AS IpiImposto  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcf , " + Chr(13)
            SQL = SQL + " " + "T" + UsuarioCodigo + "_VendaEcfFiscaisRel VendaEcfFiscais " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " VendaEcf.CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcf.GerencialOk IS NULL" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcf.Registro = VendaEcfFiscais.Registro" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Registro IN ("
            SQL = SQL + "                              SELECT Registro  " + Chr(13)
            SQL = SQL + "                              FROM " + Chr(13)
            SQL = SQL + "                              VendaEcf " + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + "                              " + PLstSel("W", ListaEmpresa, 2, "L", True, "VendaEcf.Empresa") + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + "                              AND " + Chr(13)
            SQL = SQL + "                              Data BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + "                              )"
            '********************************************************************************************************************
            SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaEcfFiscais.Cfop") + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " GROUP BY  " + Chr(13)
            SQL = SQL + " VendaEcf.Empresa ," + Chr(13)
            SQL = SQL + " VendaEcf.Ecf ," + Chr(13)
            SQL = SQL + " VendaEcf.Data ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Aliquota ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.TipoMovimento ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Cfop  ," + Chr(13)
            SQL = SQL + " VendaEcfFiscais.Decreto   " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " SELECT ROWID ,Empresa,Ecf , Data  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                '****************************************************************************************************************
                While Not (TblCons.EOF)
                    RowId = TblCons("RowId")
                    MascTip = "##/##/####": MascCpo = TblCons("Data"): Mascara: DataSql = MascRetSql
                    '************************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
                    SQL = SQL + " Registro = (" + Chr(13)
                    SQL = SQL + "            SELECT MIN(Registro) " + Chr(13)
                    SQL = SQL + "            FROM " + Chr(13)
                    SQL = SQL + "            VendaEcf" + Chr(13)
                    SQL = SQL + "            WHERE " + Chr(13)
                    SQL = SQL + "            CanceladoOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Data = " + DataSql
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                    SQL = SQL + "            )" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = ROWIDTOCHAR(" + MSqlStr(RowId) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
                    SQL = SQL + " Inicial = (" + Chr(13)
                    SQL = SQL + "            SELECT MIN(Inicial)" + Chr(13)
                    SQL = SQL + "            FROM " + Chr(13)
                    SQL = SQL + "            VendaEcf" + Chr(13)
                    SQL = SQL + "            WHERE " + Chr(13)
                    SQL = SQL + "            CanceladoOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Data = " + DataSql
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                    SQL = SQL + "            )" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = ROWIDTOCHAR(" + MSqlStr(RowId) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = "UPDATE " + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr SET " + Chr(13)
                    SQL = SQL + " Final = (" + Chr(13)
                    SQL = SQL + "            SELECT MAX(Final)" + Chr(13)
                    SQL = SQL + "            FROM " + Chr(13)
                    SQL = SQL + "            VendaEcf" + Chr(13)
                    SQL = SQL + "            WHERE " + Chr(13)
                    SQL = SQL + "            CanceladoOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Ecf = " + MSqlStr(TblCons("Ecf")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
                    SQL = SQL + "            AND " + Chr(13)
                    SQL = SQL + "            Data = " + DataSql
                    SQL = SQL + "            )" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " ROWID = ROWIDTOCHAR(" + MSqlStr(RowId) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT Count(*)  " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) <> 0 Then
                '****************************************************************************************************************
                Termometro.Visible = True
                Termometro.Min = 0
                Termometro.Value = 0
                Termometro.Max = TblCons(0) + 1
                '****************************************************************************************************************
                SQL = " SELECT *  " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + "T" + UsuarioCodigo + "_VendaEcfFiscaisAgr" + Chr(13)
                '********************************************************************************************************************
                SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaEcfFiscaisAgr.Empresa") + Chr(13)
                SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaEcfFiscaisAgr.Cfop") + Chr(13)
                '********************************************************************************************************************
                SQL = SQL + " ORDER BY Data, Ecf, Inicial " + Chr(13)
                Set TblConsVendaEcfFiscais = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                TblConsVendaEcfFiscais.MoveFirst
                '****************************************************************************************************************
                AcDia = ""
                '************************************************************************************************************
                While Not (TblConsVendaEcfFiscais.EOF)
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************************************
                    If Val(TblConsVendaEcfFiscais("Cfop")) >= 5000 Then
                        '********************************************************************************************************
                        SQL = " SELECT Cfop ,LivrosIcms , LivrosIpi FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento"))
                        Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
                        Ok = True
                        If IsNull(TblConsTipoMov("Cfop")) Then Ok = False
                        If Not (IsNull(TblConsTipoMov("Cfop"))) Then
                            If Left(TblConsTipoMov("Cfop"), 1) <> "S" Then Ok = False
                        End If
                        If IsNull(TblConsTipoMov("LivrosIcms")) Then Ok = False
                        '********************************************************************************************************
                        If Ok = True Then
                            '****************************************************************************************************
                            MascTip = "##/##/####": MascCpo = TblConsVendaEcfFiscais("Data"): Mascara: DataSql = MascRetSql
                            '****************************************************************************************************
                            SQL = " SELECT * " + Chr(13)
                            SQL = SQL + " FROM " + Chr(13)
                            SQL = SQL + " VendaEcf" + Chr(13)
                            SQL = SQL + " WHERE " + Chr(13)
                            SQL = SQL + " Registro = " + MSqlStr(TblConsVendaEcfFiscais("Registro")) + Chr(13)
                            Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
                            '****************************************************************************************************
                            If AcDia <> TblConsVendaEcf("Ecf") + CStr(TblConsVendaEcf("Data")) Then
                                SQL = " SELECT Inicial  " + Chr(13)
                                SQL = SQL + " FROM " + Chr(13)
                                SQL = SQL + " LivEcfSaldoTmp " + Chr(13)
                                SQL = SQL + " WHERE " + Chr(13)
                                SQL = SQL + " Ecf = " + MSqlStr(TblConsVendaEcf("Ecf")) + Chr(13)
                                SQL = SQL + " AND " + Chr(13)
                                MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                                SQL = SQL + " Data = " + MascRetSql
                                Set TblCons = AbreTabela.SqlSELECT(SQL)
                                If Not (TblCons.EOF) Then Acumulado = TblCons("Inicial")
                                Set TblCons = Nothing
                                AcDia = TblConsVendaEcf("Ecf") + CStr(TblConsVendaEcf("Data"))
                            End If
                            '****************************************************************************************************
                            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaTmp (" + Chr(13)
                            SQL = SQL + " Registro, " + Chr(13)
                            SQL = SQL + " Empresa, " + Chr(13)
                            SQL = SQL + " Usuario, " + Chr(13)
                            SQL = SQL + " RegFiscal, " + Chr(13)
                            SQL = SQL + " DataEmissao, " + Chr(13)
                            SQL = SQL + " Especie, " + Chr(13)
                            SQL = SQL + " NumeracaoInicial, " + Chr(13)
                            SQL = SQL + " NumeracaoFinal, " + Chr(13)
                            SQL = SQL + " Serie, " + Chr(13)
                            SQL = SQL + " SubSerie, " + Chr(13)
                            SQL = SQL + " Destinatario, " + Chr(13)
                            SQL = SQL + " TipoMovimento, " + Chr(13)
                            SQL = SQL + " Decreto, " + Chr(13)
                            SQL = SQL + " NaturezaDip, " + Chr(13)
                            SQL = SQL + " Cfop, " + Chr(13)
                            SQL = SQL + " Ciopi, " + Chr(13)
                            SQL = SQL + " Referencia, " + Chr(13)
                            SQL = SQL + " UF, " + Chr(13)
                            SQL = SQL + " ValorContabil, " + Chr(13)
                            SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                            SQL = SQL + " AliquotaIcms, " + Chr(13)
                            SQL = SQL + " ImpostoIcms, " + Chr(13)
                            SQL = SQL + " IsentasIcms, " + Chr(13)
                            SQL = SQL + " OutrasIcms, " + Chr(13)
                            SQL = SQL + " IcmsST, " + Chr(13)
                            SQL = SQL + " Complemento, " + Chr(13)
                            SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                            SQL = SQL + " AliquotaIpi, " + Chr(13)
                            SQL = SQL + " ImpostoIpi, " + Chr(13)
                            SQL = SQL + " IsentasIpi, " + Chr(13)
                            SQL = SQL + " OutrasIpi, " + Chr(13)
                            SQL = SQL + " Observacao) " + Chr(13)
                            SQL = SQL + " VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Registro")) + ", " + Chr(13)                   'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                         'Empresa
                            SQL = SQL + MSqlStr(TblConsVendaEcf("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                            SQL = SQL + MSqlStr(TblConsVendaEcf("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                            MascTip = "##/##/####": MascCpo = TblConsVendaEcf("Data"): Mascara
                            SQL = SQL + MascRetSql + ", " + Chr(13)                                             'DataEmissao
                            SQL = SQL + MSqlStr("MR") + ", " + Chr(13)                                          'Especie
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Inicial")) + ", " + Chr(13)             'NumeracaoInicial
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Final")) + ", " + Chr(13)               'NumeracaoFinal
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                        'Serie
                            SQL = SQL + MSqlStr(TblConsVendaEcf("Ecf")) + ", " + Chr(13)                        'SubSerie
                            SQL = SQL + MSqlStr(Destinatario) + ", " + Chr(13)                                  'Destinatario
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("TipoMovimento")) + ", " + Chr(13)       'TipoMovimento
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Decreto")) + ", " + Chr(13)             'Decreto
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'NaturezaDip
                            SQL = SQL + MSqlStr(TblConsVendaEcfFiscais("Cfop")) + ", " + Chr(13)                'Cfop
                            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                          'Ciopi
                            Ref = ""
                            SQL = SQL + MSqlStr(Ref) + ", " + Chr(13)                                             'Referencia
                            SQL = SQL + MSqlStr(UF) + ", " + Chr(13)                                              'UF
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Contabil")) + ", " + Chr(13)              'ValorContabil
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsBase")) + ", " + Chr(13)              'BaseCalculoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("Aliquota")) + ", " + Chr(13)              'AliquotaIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsImposto")) + ", " + Chr(13)           'ImpostoIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsIsento")) + ", " + Chr(13)            'IsentasIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsOutras")) + ", " + Chr(13)            'OutrasIcms
                            SQL = SQL + MSqlNum(TblConsVendaEcfFiscais("IcmsSt")) + ", " + Chr(13)                'IcmsST
                            COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaEcfFiscais("IcmsOutras"))
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'Complemento
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'BaseCalculoIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'AliquotaIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'ImpostoIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'IsentasIpi
                            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                             'OutrasIpi
                            '****************************************************************************************************
                            Acumulado = Acumulado + TblConsVendaEcfFiscais("Contabil")
                            If Acumulado > 0 Then
                                MascTip = "999.999.99#,##": MascCpo = Acumulado: Mascara
                                SQL = SQL + MSqlStr("ACUM.DA ECF " + TblConsVendaEcf("Ecf") + " EM " + CStr(Left(Format(TblConsVendaEcf("Data"), "DD/MM"), 5)) + " :" + MascRet + " ") + ") " + Chr(13)       'Observacao
                            Else
                                SQL = SQL + MSqlStr(" ") + ") "
                            End If
                            '****************************************************************************************************
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    TblConsVendaEcfFiscais.MoveNext
                Wend
                Set TblConsVendaEcfFiscais = Nothing
            End If
        End If
    End If
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    Termometro.Visible = False
    Screen.MousePointer = 0
    Termometro.Visible = False
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdFiltrar.Enabled = False
    CmdImprimir.Enabled = True
    CmdImprimir_Click
    '****************************************************************************************************************************
    Me.Caption = "Registro de Saídas"
    '****************************************************************************************************************************
End Sub
Private Sub BlocoX929()
    '************************************************************************************************************************
    ' BLOCO PARA X929
    '************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    Dim VrIcmsSt As Double
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: DatMin = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: DatMax = MascRetSql
    '****************************************************************************************************************************
    'Rotina Inativa
    If ChkEcf.Value = 1 Then
        '********************************************************************************************************************
        'CFOP 5102 E 6102 QUE TRANSFORAMARA EM 5929
        '********************************************************************************************************************
        SQL = " SELECT Count(*)  " + Chr(13)
        SQL = SQL + " FROM VendaPedido," + Chr(13)
        SQL = SQL + " " + "T" + UsuarioCodigo + "_VendaPedidoFiscaisRel VendaPedidoFiscais," + Chr(13)
        SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
        SQL = SQL + " Cep," + Chr(13)
        SQL = SQL + " CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
        SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
        SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
        SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaPedidoFiscais.Cfop") + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + " AND  VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
        SQL = SQL + " AND  VendaPedido.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND  VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND  SUBSTR(VendaPedido.Cfop,2,3) IN '929'" + Chr(13)
        SQL = SQL + " AND  CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
        SQL = SQL + " AND  CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
        SQL = SQL + " AND  CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
            '****************************************************************************************************************
            Termometro.Visible = True
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = TblCons(0) + 1
            '****************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " VendaPedido.Registro," + Chr(13)
            SQL = SQL + " VendaPedido.CanceladoOk," + Chr(13)
            SQL = SQL + " VendaPedido.UsuarioCadastro," + Chr(13)
            SQL = SQL + " VendaPedido.RegFiscal," + Chr(13)
            SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
            SQL = SQL + " VendaPedido.Nota," + Chr(13)
            SQL = SQL + " VendaPedido.Serie," + Chr(13)
            SQL = SQL + " VendaPedido.Destinatario," + Chr(13)
            SQL = SQL + " VendaPedido.ValorContabil," + Chr(13)
            SQL = SQL + " VendaPedido.Cfop," + Chr(13)
            SQL = SQL + " VendaPedido.TipoMovimento AS TipoMovimento," + Chr(13)
            SQL = SQL + " NVL(CadTipoMovimento.Decreto,'0000') AS Decreto," + Chr(13)
            SQL = SQL + " VendaPedido.ValorContabil AS Contabil " + " ," + Chr(13)
            SQL = SQL + " " + MSqlStr("0") + " AS IcmsBase," + Chr(13)
            SQL = SQL + " " + MSqlNum("0") + " AS IcmsImposto," + Chr(13)
            SQL = SQL + " " + MSqlNum("0") + " AS Aliquota," + Chr(13)
            SQL = SQL + " " + MSqlNum("0") + " AS IcmsIsento," + Chr(13)
            SQL = SQL + " VendaPedido.ValorContabil AS IcmsOutras," + Chr(13)
            SQL = SQL + " " + MSqlNum("0") + " AS IcmsSt," + Chr(13)
            SQL = SQL + " " + MSqlNum("0") + " AS IpiBase," + Chr(13)
            SQL = SQL + " " + MSqlNum("0") + " AS IpiImposto," + Chr(13)
            SQL = SQL + " " + MSqlNum("0") + " AS IpiCredito," + Chr(13)
            SQL = SQL + " " + MSqlNum("0") + " AS IpiIsento, " + Chr(13)
            SQL = SQL + " " + MSqlNum("0") + " AS IpiOutras, " + Chr(13)
            SQL = SQL + " Cep.UF AS UF  " + Chr(13)
            SQL = SQL + " FROM VendaPedido," + Chr(13)
            SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
            SQL = SQL + " Cep, CadTipoMovimento " + Chr(13)
            SQL = SQL + " WHERE Destinatario.Cep = Cep.Codigo " + Chr(13)
            SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
            SQL = SQL + " AND   VendaPedido.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
            SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaPedido.Cfop") + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " AND  VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax
            SQL = SQL + " AND  VendaPedido.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND  VendaPedido.Cfop >= " + MSqlStr("5000") + Chr(13)
            SQL = SQL + " AND  SUBSTR(VendaPedido.Cfop,2,3) IN '929'" + Chr(13)
            SQL = SQL + " AND  CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
            SQL = SQL + " AND  CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
            SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro " + Chr(13)
            Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************************
            TblConsVendaPedido.MoveFirst
            '****************************************************************************************************************
            While Not (TblConsVendaPedido.EOF)
                '************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '************************************************************************************************************
                SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaTmp (" + Chr(13)
                SQL = SQL + " Registro, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + " Usuario, " + Chr(13)
                SQL = SQL + " RegFiscal, " + Chr(13)
                SQL = SQL + " DataEmissao, " + Chr(13)
                SQL = SQL + " Especie, " + Chr(13)
                SQL = SQL + " NumeracaoInicial, " + Chr(13)
                SQL = SQL + " NumeracaoFinal, " + Chr(13)
                SQL = SQL + " Serie, " + Chr(13)
                SQL = SQL + " SubSerie, " + Chr(13)
                SQL = SQL + " Destinatario, " + Chr(13)
                SQL = SQL + " TipoMovimento, " + Chr(13)
                SQL = SQL + " Decreto, " + Chr(13)
                SQL = SQL + " NaturezaDip, " + Chr(13)
                SQL = SQL + " Cfop, " + Chr(13)
                SQL = SQL + " Ciopi, " + Chr(13)
                SQL = SQL + " Referencia, " + Chr(13)
                SQL = SQL + " UF, " + Chr(13)
                SQL = SQL + " ValorContabil, " + Chr(13)
                SQL = SQL + " BaseCalculoIcms, " + Chr(13)
                SQL = SQL + " AliquotaIcms, " + Chr(13)
                SQL = SQL + " ImpostoIcms, " + Chr(13)
                SQL = SQL + " IsentasIcms, " + Chr(13)
                SQL = SQL + " OutrasIcms, " + Chr(13)
                SQL = SQL + " IcmsST, " + Chr(13)
                SQL = SQL + " Complemento, " + Chr(13)
                SQL = SQL + " BaseCalculoIpi, " + Chr(13)
                SQL = SQL + " AliquotaIpi, " + Chr(13)
                SQL = SQL + " ImpostoIpi, " + Chr(13)
                SQL = SQL + " IsentasIpi, " + Chr(13)
                SQL = SQL + " OutrasIpi, " + Chr(13)
                SQL = SQL + " Observacao) " + Chr(13)
                SQL = SQL + " VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                   'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
                SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
                SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
                MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
                SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEmissao
                If TblConsVendaPedido("Serie") <> "CT" Then
                   SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                          'Especie
                Else
                   SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                          'Especie
                End If
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
                SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
                If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                    If TblConsVendaPedido("Serie") <> "CT" Then
                       SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)               'Serie
                    Else
                       SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                      'Serie
                    End If
                Else
                    SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
                End If
                SQL = SQL + MSqlStr("") + ", " + Chr(13)                                               'SubSerie
                SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
                SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
                SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
                SQL = SQL + MSqlStr(Left(TblConsVendaPedido("Cfop"), 1) + "929") + ", " + Chr(13)      'Cfop
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
                SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
                SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
                SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                   'ValorContabil
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsBase")) + ", " + Chr(13)                   'BaseCalculoIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("Aliquota")) + ", " + Chr(13)                   'AliquotaIcms
                SQL = SQL + MSqlNum(Int(TblConsVendaPedido("IcmsImposto") * 100 + 0.5) / 100) + ", " + Chr(13)   'ImpostoIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsIsento")) + ", " + Chr(13)                 'IsentasIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsOutras")) + ", " + Chr(13)                 'OutrasIcms
                SQL = SQL + MSqlNum(TblConsVendaPedido("IcmsSt")) + ", " + Chr(13)                     'IcmsST
                COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
                SQL = SQL + MSqlNum(COMPLEMENTO) + ", " + Chr(13)                                      'Complemento
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiBase")) + ", " + Chr(13)                    'BaseCalculoIpi
                If TblConsVendaPedido("IpiBase") <> 0 Then
                    AliquotaIpi = TblConsVendaPedido("IpiCredito") / TblConsVendaPedido("IpiBase") * 100
                Else
                    AliquotaIpi = 0
                End If
                SQL = SQL + MSqlNum(AliquotaIpi) + ", " + Chr(13)                                      'AliquotaIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiImposto")) + ", " + Chr(13)                 'ImpostoIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiIsento")) + ", " + Chr(13)                  'IsentasIpi
                SQL = SQL + MSqlNum(TblConsVendaPedido("IpiOutras")) + ", " + Chr(13)                  'OutrasIpi
                If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                    SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                      'Observacao
                Else
                    SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                          'Observacao
                End If
                AbreTabela.SqlSELECT (SQL)
                TblConsVendaPedido.MoveNext
            Wend
            Termometro.Value = Termometro.Max
            Set TblConsVendaPedido = Nothing
        End If
    End If
    '************************************************************************************************************************
    'CFOP DIFERENTES DE 5102 E 6102
    '************************************************************************************************************************
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaPedido," + Chr(13)
    SQL = SQL + " " + "T" + UsuarioCodigo + "_VendaPedidoFiscaisRel VendaPedidoFiscais," + Chr(13)
    SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
    SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
    SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
    SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaPedidoFiscais.Cfop") + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " AND  VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
    SQL = SQL + " AND  VendaPedido.Nota IS NOT NULL" + Chr(13)
    SQL = SQL + " AND  VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
    SQL = SQL + " AND  SUBSTR(VendaPedidoFiscais.Cfop,2,3) = " + MSqlStr("929") + Chr(13)
    SQL = SQL + " AND  CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
    SQL = SQL + " AND  CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        '********************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TblCons(0) + 1
        '********************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " VendaPedido.Registro," + Chr(13)
        SQL = SQL + " Max(VendaPedido.CanceladoOk) AS CanceladoOk," + Chr(13)
        SQL = SQL + " Max(VendaPedido.UsuarioCadastro) AS UsuarioCadastro," + Chr(13)
        SQL = SQL + " Max(VendaPedido.RegFiscal) AS RegFiscal," + Chr(13)
        SQL = SQL + " VendaPedido.DataPedido," + Chr(13)
        SQL = SQL + " Max(VendaPedido.Nota) AS Nota," + Chr(13)
        SQL = SQL + " Max(VendaPedido.Serie) AS Serie," + Chr(13)
        SQL = SQL + " Max(VendaPedido.Destinatario) AS Destinatario," + Chr(13)
        SQL = SQL + " Sum(VendaPedido.ValorContabil) AS ValorContabil," + Chr(13)
        SQL = SQL + " VendaPedidoFiscais.Cfop," + Chr(13)
        SQL = SQL + " Max(VendaPedidoFiscais.TipoMovimento) AS TipoMovimento," + Chr(13)
        SQL = SQL + " Max(VendaPedidoFiscais.Decreto) AS Decreto," + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IcmsBase + VendaPedidoFiscais.IcmsIsento + VendaPedidoFiscais.IcmsOutras  + VendaPedidoFiscais.IpiCredito + VendaPedidoFiscais.IcmsSt)  As Contabil," + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IcmsBase) AS IcmsBase," + Chr(13)
        SQL = SQL + " Max(VendaPedidoFiscais.Aliquota) AS Aliquota," + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IcmsIsento) AS IcmsIsento," + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IcmsOutras) AS IcmsOutras," + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IcmsSt) AS IcmsSt," + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IpiBase) AS IpiBase," + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IpiImposto) AS IpiImposto," + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IpiCredito) AS IpiCredito," + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IpiIsento) AS IpiIsento, " + Chr(13)
        SQL = SQL + " Sum(VendaPedidoFiscais.IpiOutras) AS IpiOutras, " + Chr(13)
        SQL = SQL + " Max(Cep.UF) AS UF , " + Chr(13)
        SQL = SQL + " Max(VendaPedido.Observacao) AS Observacao," + Chr(13)
        SQL = SQL + " VendaPedido.Cupom"
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " VendaPedido," + Chr(13)
        SQL = SQL + " " + "T" + UsuarioCodigo + "_VendaPedidoFiscaisRel VendaPedidoFiscais," + Chr(13)
        SQL = SQL + " " + TabelaDestinatario + " Destinatario ," + Chr(13)
        SQL = SQL + " Cep," + Chr(13)
        SQL = SQL + " CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE VendaPedido.Registro = VendaPedidoFiscais.Registro " + Chr(13)
        SQL = SQL + " AND   Destinatario.Cep = Cep.Codigo " + Chr(13)
        SQL = SQL + " AND   Destinatario.Codigo = VendaPedido.Destinatario" + Chr(13)
        SQL = SQL + " AND   VendaPedidoFiscais.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "VendaPedido.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "VendaPedidoFiscais.Cfop") + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + " AND   VendaPedido.DataPedido BETWEEN " + DatMin + " AND " + DatMax + Chr(13)
        SQL = SQL + " AND   VendaPedido.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   VendaPedidoFiscais.Cfop >= " + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND   SUBSTR(VendaPedidoFiscais.Cfop,2,3) = " + MSqlStr("929") + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.Cfop BETWEEN 'S000' AND 'S999'" + Chr(13)
        SQL = SQL + " AND   CadTipoMovimento.LivrosIcms = " + MSqlStr("X") + Chr(13)
        SQL = SQL + " GROUP BY VendaPedido.DataPedido, VendaPedido.Registro, VendaPedidoFiscais.Cfop,VendaPedido.Cupom " + Chr(13)
        SQL = SQL + " ORDER BY VendaPedido.DataPedido, VendaPedido.Registro, VendaPedidoFiscais.Cfop " + Chr(13)
        Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
        '********************************************************************************************************************
        TblConsVendaPedido.MoveFirst
        '********************************************************************************************************************
        Ac = ""
        While Not (TblConsVendaPedido.EOF)
            '****************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '****************************************************************************************************************
            VrIcmsSt = 0
            '****************************************************************************************************************
            If Ac <> TblConsVendaPedido("Registro") Then
                Ac = TblConsVendaPedido("Registro")
                SQL = " SELECT IcmsSt  " + Chr(13)
                SQL = SQL + " FROM VendaPedido" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Ac)
                Set TblConsVendaPedidoSt = AbreTabela.SqlSELECT(SQL)
                VrIcmsSt = MVal(TblConsVendaPedidoSt("IcmsSt"))
                Set TblConsVendaPedidoSt = Nothing
            End If
            '****************************************************************************************************************
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaTmp (" + Chr(13)
            SQL = SQL + " Registro, " + Chr(13)
            SQL = SQL + " Empresa, " + Chr(13)
            SQL = SQL + " Usuario, " + Chr(13)
            SQL = SQL + " RegFiscal, " + Chr(13)
            SQL = SQL + " DataEmissao, " + Chr(13)
            SQL = SQL + " Especie, " + Chr(13)
            SQL = SQL + " NumeracaoInicial, " + Chr(13)
            SQL = SQL + " NumeracaoFinal, " + Chr(13)
            SQL = SQL + " Serie, " + Chr(13)
            SQL = SQL + " SubSerie, " + Chr(13)
            SQL = SQL + " Destinatario, " + Chr(13)
            SQL = SQL + " TipoMovimento, " + Chr(13)
            SQL = SQL + " Decreto, " + Chr(13)
            SQL = SQL + " NaturezaDip, " + Chr(13)
            SQL = SQL + " Cfop, " + Chr(13)
            SQL = SQL + " Ciopi, " + Chr(13)
            SQL = SQL + " Referencia, " + Chr(13)
            SQL = SQL + " UF, " + Chr(13)
            SQL = SQL + " ValorContabil, " + Chr(13)
            SQL = SQL + " BaseCalculoIcms, " + Chr(13)
            SQL = SQL + " AliquotaIcms, " + Chr(13)
            SQL = SQL + " ImpostoIcms, " + Chr(13)
            SQL = SQL + " IsentasIcms, " + Chr(13)
            SQL = SQL + " OutrasIcms, " + Chr(13)
            SQL = SQL + " IcmsST, " + Chr(13)
            SQL = SQL + " VrIcmsSt, " + Chr(13)
            SQL = SQL + " Complemento, " + Chr(13)
            SQL = SQL + " BaseCalculoIpi, " + Chr(13)
            SQL = SQL + " AliquotaIpi, " + Chr(13)
            SQL = SQL + " ImpostoIpi, " + Chr(13)
            SQL = SQL + " IsentasIpi, " + Chr(13)
            SQL = SQL + " OutrasIpi, " + Chr(13)
            SQL = SQL + " Observacao) " + Chr(13)
            SQL = SQL + " VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(TblConsVendaPedido("Registro")) + ", " + Chr(13)                   'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
            SQL = SQL + MSqlStr(TblConsVendaPedido("UsuarioCadastro")) + ", " + Chr(13)            'Usuario
            SQL = SQL + MSqlStr(TblConsVendaPedido("RegFiscal")) + ", " + Chr(13)                  'RegFiscal
            MascTip = "##/##/####": MascCpo = TblConsVendaPedido("DataPedido"): Mascara
            SQL = SQL + MascRetSql + ", " + Chr(13)                                                'DataEmissao
            If TblConsVendaPedido("Serie") <> "CT" Then
               SQL = SQL + MSqlStr("NF") + ", " + Chr(13)                                          'Especie
            Else
               SQL = SQL + MSqlStr("CT") + ", " + Chr(13)                                          'Especie
            End If
            SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoInicial
            SQL = SQL + MSqlStr(TblConsVendaPedido("Nota")) + ", " + Chr(13)                       'NumeracaoFinal
            If Not (IsNull(TblConsVendaPedido("Serie"))) Then
                If TblConsVendaPedido("Serie") <> "CT" Then
                   SQL = SQL + MSqlStr(TblConsVendaPedido("Serie")) + ", " + Chr(13)               'Serie
                Else
                   SQL = SQL + MSqlStr("UN") + ", " + Chr(13)                                      'Serie
                End If
            Else
                SQL = SQL + MSqlStr("1") + ", " + Chr(13)                                          'Serie
            End If
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'SubSerie
            SQL = SQL + MSqlStr(TblConsVendaPedido("Destinatario")) + ", " + Chr(13)               'Destinatario
            SQL = SQL + MSqlStr(TblConsVendaPedido("TipoMovimento")) + ", " + Chr(13)              'TipoMovimento
            SQL = SQL + MSqlStr(TblConsVendaPedido("Decreto")) + ", " + Chr(13)                    'Decreto
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'NaturezaDip
            SQL = SQL + MSqlStr(TblConsVendaPedido("Cfop")) + ", " + Chr(13)                       'Cfop
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Ciopi
            SQL = SQL + MSqlStr("  ") + ", " + Chr(13)                                             'Referencia
            SQL = SQL + MSqlStr(TblConsVendaPedido("UF")) + ", " + Chr(13)                         'UF
            If Right(TblConsVendaPedido("Cfop"), 3) <> "929" Then
                SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)                   'ValorContabil
            Else
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
            End If
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'BaseCalculoIcms
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'AliquotaIcms
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'ImpostoIcms
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'IsentasIcms
            If Right(TblConsVendaPedido("Cfop"), 3) <> "929" Then
                SQL = SQL + MSqlNum(TblConsVendaPedido("Contabil")) + ", " + Chr(13)
            Else
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)                                            'OutrasIcms
            End If
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'IcmsST
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'VrIcmsSt
            COMPLEMENTO = 0: If TipoEmpresa = "C" Then COMPLEMENTO = MVal(TblConsVendaPedido("IpiCredito"))
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'Complemento
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'BaseCalculoIpi
            AliquotaIpi = 0
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'AliquotaIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'ImpostoIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'IsentasIpi
            SQL = SQL + MSqlNum("0") + ", " + Chr(13)                                              'OutrasIpi
            If Not (IsNull(TblConsVendaPedido("CanceladoOk"))) Then
                SQL = SQL + MSqlStr("NOTA FISCAL CANCELADA") + ") " + Chr(13)                       'Observacao
            Else
'                If Right(TblConsVendaPedido("Cfop"), 3) = "929" Then
'                    ObsOk = ""
'                    ObsTxt = Replace(TblConsVendaPedido("Observacao"), ".2o.ART.135-RICMS", "")
'                    For A = 44 To Len(ObsTxt) Step 21
'                        ObsTmp = Trim(Mid(ObsTxt, A, 6))
'                        If Len(ObsTmp) = 6 And MVal(ObsTmp) <> 0 Then ObsOk = ObsOk + ObsTmp + " "
'                    Next A
'                    SQL = SQL + MSqlStr(Left(ObsOk, 255)) + ") " + Chr(13)                                          'Observacao
'                Else
'                    SQL = SQL + MSqlStr(" ") + ") " + Chr(13)                                           'Observacao
'                End If
                If Right(TblConsVendaPedido("Cfop"), 3) = "929" Then
                    SQL = SQL + MSqlStr("Nota Fiscal base Cupom, referenciando o cupom nº" + TblConsVendaPedido("Cupom") + " e AS informações nele contidas.") + ")"
                
                End If
            End If
            AbreTabela.SqlSELECT (SQL)
            TblConsVendaPedido.MoveNext
        Wend
        Termometro.Value = Termometro.Max
        Set TblConsVendaPedido = Nothing
    End If
End Sub
Private Sub NotaInutCancDeng()
        '********************************************************************************************************************************
        '********************************************************************************************************************************
        '********************************************************************************************************************************
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaTmp (" + Chr(13)
        SQL = SQL + " Registro, " + Chr(13)
        SQL = SQL + " Empresa, " + Chr(13)
        SQL = SQL + " Usuario, " + Chr(13)
        SQL = SQL + " RegFiscal, " + Chr(13)
        SQL = SQL + " DataEmissao, " + Chr(13)
        SQL = SQL + " Especie, " + Chr(13)
        SQL = SQL + " NumeracaoInicial, " + Chr(13)
        SQL = SQL + " NumeracaoFinal, " + Chr(13)
        SQL = SQL + " Serie, " + Chr(13)
        SQL = SQL + " SubSerie, " + Chr(13)
        SQL = SQL + " Destinatario, " + Chr(13)
        SQL = SQL + " TipoMovimento, " + Chr(13)
        SQL = SQL + " Decreto, " + Chr(13)
        SQL = SQL + " NaturezaDip, " + Chr(13)
        SQL = SQL + " Cfop, " + Chr(13)
        SQL = SQL + " Ciopi, " + Chr(13)
        SQL = SQL + " Referencia, " + Chr(13)
        SQL = SQL + " UF, " + Chr(13)
        SQL = SQL + " ValorContabil, " + Chr(13)
        SQL = SQL + " BaseCalculoIcms, " + Chr(13)
        SQL = SQL + " AliquotaIcms, " + Chr(13)
        SQL = SQL + " ImpostoIcms, " + Chr(13)
        SQL = SQL + " IsentasIcms, " + Chr(13)
        SQL = SQL + " OutrasIcms, " + Chr(13)
        SQL = SQL + " IcmsST, " + Chr(13)
        SQL = SQL + " VrIcmsSt, " + Chr(13)
        SQL = SQL + " Complemento, " + Chr(13)
        SQL = SQL + " BaseCalculoIpi, " + Chr(13)
        SQL = SQL + " AliquotaIpi, " + Chr(13)
        SQL = SQL + " ImpostoIpi, " + Chr(13)
        SQL = SQL + " IsentasIpi, " + Chr(13)
        SQL = SQL + " OutrasIpi, " + Chr(13)
        SQL = SQL + " Observacao) " + Chr(13)
        SQL = SQL + " SELECT P.Registro," + Chr(13)
        SQL = SQL + "        P.Empresa," + Chr(13)
        SQL = SQL + "        P.UsuarioCadastro," + Chr(13)
        SQL = SQL + "        P.RegFiscal," + Chr(13)
        SQL = SQL + "        P.DataPedido," + Chr(13)
        SQL = SQL + "        'NF' AS Especie, " + Chr(13)
        SQL = SQL + "        P.Nota," + Chr(13)
        SQL = SQL + "        P.Nota," + Chr(13)
        SQL = SQL + "        P.Serie," + Chr(13)
        SQL = SQL + "        ' ' AS SubSerie, " + Chr(13)
        SQL = SQL + "        P.Destinatario," + Chr(13)
        SQL = SQL + "        P.TipoMovimento," + Chr(13)
        SQL = SQL + "        P.Cfop," + Chr(13)
        SQL = SQL + "        ' ' AS NaturezaDip," + Chr(13)
        SQL = SQL + "        P.Cfop," + Chr(13)
        SQL = SQL + "        ' ' AS Ciopi," + Chr(13)
        SQL = SQL + "        ' ' AS Referencia," + Chr(13)
        SQL = SQL + "        C.UF," + Chr(13)
        SQL = SQL + "        0 AS ValorContabil," + Chr(13)
        SQL = SQL + "        0 AS BaseCalculoIcms," + Chr(13)
        SQL = SQL + "        0 As AliquotaIcms," + Chr(13)
        SQL = SQL + "        0 AS ImpostoIcms," + Chr(13)
        SQL = SQL + "        0 AS IsentasIcms," + Chr(13)
        SQL = SQL + "        0 As OutrasIcms," + Chr(13)
        SQL = SQL + "        0 AS IcmsST," + Chr(13)
        SQL = SQL + "        0 AS VrIcmsSt," + Chr(13)
        SQL = SQL + "        0 AS Complemento," + Chr(13)
        SQL = SQL + "        0 AS BaseCalculoIpi," + Chr(13)
        SQL = SQL + "        0 AS AliquotaIpi," + Chr(13)
        SQL = SQL + "        0 AS ImpostoIpi," + Chr(13)
        SQL = SQL + "        0 AS IsentasIpi," + Chr(13)
        SQL = SQL + "        0 AS OutrasIpi," + Chr(13)
        SQL = SQL + "        CASE WHEN P.Situacaodocfiscal = '02' THEN" + Chr(13)
        SQL = SQL + "          'NOTA FISCAL CANCELADA'" + Chr(13)
        SQL = SQL + "        ELSE " + Chr(13)
        SQL = SQL + "          'NOTA FISCAL DENEGADA'" + Chr(13)
        SQL = SQL + "        END Observacao" + Chr(13)
        SQL = SQL + "        FROM VendaPedido P," + Chr(13)
        SQL = SQL + "             CadDestinatario D," + Chr(13)
        SQL = SQL + "             Cep C" + Chr(13)
        SQL = SQL + " WHERE P.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", ListaCfop, 4, "L", True, "P.Cfop") + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + " AND P.Cfop > '5000'" + Chr(13)
        SQL = SQL + " AND P.Destinatario = D.Codigo" + Chr(13)
        SQL = SQL + " AND D.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND P.SituacaoDocFiscal in ('02', '04')" + Chr(13)
        SQL = SQL + " AND P.TipoMovimento in (SELECT Codigo FROM CadTipoMovimento Where LivrosIcms = 'X')" + Chr(13)
        SQL = SQL + " AND EntSai = 'S'" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************************
        '********************************************************************************************************************************
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaTmp (" + Chr(13)
        SQL = SQL + " Registro, " + Chr(13)
        SQL = SQL + " Empresa, " + Chr(13)
        SQL = SQL + " Usuario, " + Chr(13)
        SQL = SQL + " RegFiscal, " + Chr(13)
        SQL = SQL + " DataEmissao, " + Chr(13)
        SQL = SQL + " Especie, " + Chr(13)
        SQL = SQL + " NumeracaoInicial, " + Chr(13)
        SQL = SQL + " NumeracaoFinal, " + Chr(13)
        SQL = SQL + " Serie, " + Chr(13)
        SQL = SQL + " SubSerie, " + Chr(13)
        SQL = SQL + " Destinatario, " + Chr(13)
        SQL = SQL + " TipoMovimento, " + Chr(13)
        SQL = SQL + " Decreto, " + Chr(13)
        SQL = SQL + " NaturezaDip, " + Chr(13)
        SQL = SQL + " Cfop, " + Chr(13)
        SQL = SQL + " Ciopi, " + Chr(13)
        SQL = SQL + " Referencia, " + Chr(13)
        SQL = SQL + " UF, " + Chr(13)
        SQL = SQL + " ValorContabil, " + Chr(13)
        SQL = SQL + " BaseCalculoIcms, " + Chr(13)
        SQL = SQL + " AliquotaIcms, " + Chr(13)
        SQL = SQL + " ImpostoIcms, " + Chr(13)
        SQL = SQL + " IsentasIcms, " + Chr(13)
        SQL = SQL + " OutrasIcms, " + Chr(13)
        SQL = SQL + " IcmsST, " + Chr(13)
        SQL = SQL + " VrIcmsSt, " + Chr(13)
        SQL = SQL + " Complemento, " + Chr(13)
        SQL = SQL + " BaseCalculoIpi, " + Chr(13)
        SQL = SQL + " AliquotaIpi, " + Chr(13)
        SQL = SQL + " ImpostoIpi, " + Chr(13)
        SQL = SQL + " IsentasIpi, " + Chr(13)
        SQL = SQL + " OutrasIpi, " + Chr(13)
        SQL = SQL + " Observacao) " + Chr(13)
        SQL = SQL + " SELECT P.Nota," + Chr(13)
        SQL = SQL + "        P.Empresa," + Chr(13)
        SQL = SQL + "        ' ' AS UsuarioCadastro," + Chr(13)
        SQL = SQL + "        ' ' AS RegFiscal," + Chr(13)
        SQL = SQL + "        P.Data," + Chr(13)
        SQL = SQL + "        'NF' AS Especie, " + Chr(13)
        SQL = SQL + "        P.Nota," + Chr(13)
        SQL = SQL + "        P.Nota," + Chr(13)
        SQL = SQL + "        P.Serie," + Chr(13)
        SQL = SQL + "        ' ' AS SubSerie, " + Chr(13)
        SQL = SQL + "        ' ' AS Destinatario," + Chr(13)
        SQL = SQL + "        '000' AS TipoMovimento," + Chr(13)
        SQL = SQL + "        '5102' AS Cfop," + Chr(13)
        SQL = SQL + "        ' ' AS NaturezaDip," + Chr(13)
        SQL = SQL + "        '5102' AS Cfop," + Chr(13)
        SQL = SQL + "        ' ' AS Ciopi," + Chr(13)
        SQL = SQL + "        ' ' AS Referencia," + Chr(13)
        SQL = SQL + "        'SP' AS UF," + Chr(13)
        SQL = SQL + "        0 AS ValorContabil," + Chr(13)
        SQL = SQL + "        0 AS BaseCalculoIcms," + Chr(13)
        SQL = SQL + "        0 As AliquotaIcms," + Chr(13)
        SQL = SQL + "        0 AS ImpostoIcms," + Chr(13)
        SQL = SQL + "        0 AS IsentasIcms," + Chr(13)
        SQL = SQL + "        0 As OutrasIcms," + Chr(13)
        SQL = SQL + "        0 AS IcmsST," + Chr(13)
        SQL = SQL + "        0 AS VrIcmsSt," + Chr(13)
        SQL = SQL + "        0 AS Complemento," + Chr(13)
        SQL = SQL + "        0 AS BaseCalculoIpi," + Chr(13)
        SQL = SQL + "        0 AS AliquotaIpi," + Chr(13)
        SQL = SQL + "        0 AS ImpostoIpi," + Chr(13)
        SQL = SQL + "        0 AS IsentasIpi," + Chr(13)
        SQL = SQL + "        0 AS OutrasIpi," + Chr(13)
        SQL = SQL + "        'NÚMERO DA NOTA FISCAL INUTILIZADA' AS Observacao" + Chr(13)
        SQL = SQL + "        FROM NotaInutilizada P" + Chr(13)
        SQL = SQL + " WHERE P.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + PLstSel("A", ListaEmpresa, 2, "L", True, "P.Empresa") + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + " AND P.Nota IS NOT NULL " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************************
End Sub
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo + "         " + ListaRelatorio.List(ListaRelatorio.ListIndex)
End Sub
Private Sub CmdImprimir_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos ..."
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128),"
    SQL = SQL + " UltPagina  NUMBER(5),"
    SQL = SQL + " LIVRO  NUMBER(5))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.Selected(A) = True Then
            '********************************************************************************************************************
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
            SQL = SQL + " (EMPRESA,PERIODO,UltPagina,LIVRO)"
            SQL = SQL + " VALUES ("
            SQL = SQL + MSqlStr(Left(ListaEmpresa.List(A), 2)) + ","
            SQL = SQL + MSqlStr(" PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + ","
            SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ","
            SQL = SQL + MSqlStr(Val(TxtLivro)) + ")"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivSaidaRel"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_LivSaidaRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivSaidaTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE   " + "T" + UsuarioCodigo + "_LivSaidaRel @@R@@ SET" + Chr(13)
    SQL = SQL + " (@@R.@@NumeracaoInicial,@@R.@@NumeracaoFinal) = (SELECT Min(LPAD (C.Cupom,9,'0')) ,Max(LPAD (C.Cupom,9,'0'))" + Chr(13)
    SQL = SQL + "                                              FROM   VendaEcfCupom C" + Chr(13)
    SQL = SQL + "                                              WHERE @@R.@@Registro = C.Registro" + Chr(13)
    SQL = SQL + "                                              )" + Chr(13)
    SQL = SQL + " WHERE @@R.@@Especie = 'MR'" + Chr(13)
    SQL = SQL + " AND   EXISTS (SELECT 1 FROM   VendaEcfCupom C" + Chr(13)
    SQL = SQL + "               WHERE @@R.@@Registro = C.Registro" + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
   'If UsuarioBanco = "PG" Then
   '    SQL = "@@@ALTER TABLE  T" + UsuarioCodigo + "_LivSaidaRel DROP COLUMN IF EXISTS TipoPdv"
   '    AbreTabela.SqlSELECT (SQL)
   '    SQL = "@@@ALTER TABLE  T" + UsuarioCodigo + "_LivSaidaRel ADD TipoPdv  VARCHAR(10)"
   '    AbreTabela.SqlSELECT (SQL)
   'End If
   'If UsuarioBanco = "ORACLE" Then
   '    SQL = " ALTER TABLE  T" + UsuarioCodigo + "_LivSaidaRel DROP (TipoPdv) CASCADE"
   '    AbreTabela.SqlSELECT (SQL)
   '    SQL = " ALTER TABLE  T" + UsuarioCodigo + "_LivSaidaRel ADD (TipoPdv  VARCHAR2(10))"
   '    AbreTabela.SqlSELECT (SQL)
   'End If
    '****************************************************************************************************************************
    SQL = " SELECT *  " + Chr(13)
    SQL = SQL + " FROM  T" + UsuarioCodigo + "_LivSaidaRel"
    SQL = SQL + " WHERE Especie = 'MR'" + Chr(13)
    Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsEcf.EOF) Then
       TblConsEcf.MoveFirst
       While Not (TblConsEcf.EOF)
            SQL = " SELECT Registro  " + Chr(13)
            SQL = SQL + " FROM  VendaEcfCupomNfce" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
            SQL = SQL + " AND   Cupom >= " + MSqlStr(TblConsEcf("NumeracaoInicial")) + Chr(13)
            SQL = SQL + " AND   Cupom <= " + MSqlStr(TblConsEcf("NumeracaoFinal")) + Chr(13)
            SQL = SQL + " AND   SUBSTR(Chave_Acesso,21,2)= '65'" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                SQL = " UPDATE   T" + UsuarioCodigo + "_LivSaidaRel R SET" + Chr(13)
                SQL = SQL + " Serie = 'NF',SubSerie = 'CE'," + Chr(13)
                SQL = SQL + " TipoPdv = 'NFCE'," + Chr(13)
                SQL = SQL + " Observacao = REPLACE(Observacao , '@W#E$R', 'NFCE')" + Chr(13)
                SQL = SQL + " WHERE Especie = 'MR'" + Chr(13)
                SQL = SQL + " AND   NumeracaoInicial= " + MSqlStr(TblConsEcf("NumeracaoInicial")) + Chr(13)
                SQL = SQL + " AND   NumeracaoFinal= " + MSqlStr(TblConsEcf("NumeracaoFinal")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblCons = Nothing
            SQL = " SELECT Registro  " + Chr(13)
            SQL = SQL + " FROM  VendaEcfCupomNfce" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
            SQL = SQL + " AND   Cupom >= " + MSqlStr(TblConsEcf("NumeracaoInicial")) + Chr(13)
            SQL = SQL + " AND   Cupom <= " + MSqlStr(TblConsEcf("NumeracaoFinal")) + Chr(13)
            SQL = SQL + " AND   SUBSTR(Chave_Acesso,21,2)= '59'" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                SQL = " UPDATE   T" + UsuarioCodigo + "_LivSaidaRel R SET" + Chr(13)
                SQL = SQL + " Serie = 'NF',SubSerie = 'SA'," + Chr(13)
                SQL = SQL + " TipoPdv = 'SAT'," + Chr(13)
                SQL = SQL + " Observacao = REPLACE(Observacao , '@W#E$R', 'SAT')" + Chr(13)
                SQL = SQL + " WHERE Especie = 'MR'" + Chr(13)
                SQL = SQL + " AND   NumeracaoInicial= " + MSqlStr(TblConsEcf("NumeracaoInicial")) + Chr(13)
                SQL = SQL + " AND   NumeracaoFinal= " + MSqlStr(TblConsEcf("NumeracaoFinal")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblCons = Nothing

            TblConsEcf.MoveNext
       Wend
    End If
    Set TblConsEcf = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE   T" + UsuarioCodigo + "_LivSaidaRel R SET" + Chr(13)
    SQL = SQL + " TipoPdv = NVL(TipoPdv,'ECF')," + Chr(13)
    SQL = SQL + " Observacao = REPLACE(Observacao , '@W#E$R', 'ECF')" + Chr(13)
    SQL = SQL + " WHERE Especie = 'MR'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
   'SQL = " ALTER TABLE  T" + UsuarioCodigo + "_LivSaidaRel ADD (Pdv  VARCHAR2(4))"
   'AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = " UPDATE   T" + UsuarioCodigo + "_LivSaidaRel  R SET" + Chr(13)
        SQL = SQL + " Pdv = (SELECT E.Ecf" + Chr(13)
        SQL = SQL + "        FROM   VendaEcf E" + Chr(13)
        SQL = SQL + "        WHERE  R.Registro = E.Registro" + Chr(13)
        SQL = SQL + "        AND    R.Empresa = E.Empresa" + Chr(13)
        SQL = SQL + "       )" + Chr(13)
        SQL = SQL + "  WHERE  EXISTS(SELECT 1" + Chr(13)
        SQL = SQL + "                FROM   VendaEcf E" + Chr(13)
        SQL = SQL + "                WHERE  R.Registro = E.Registro" + Chr(13)
        SQL = SQL + "                AND    R.Empresa = E.Empresa" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        SQL = SQL + "  AND    R.Especie = 'MR'" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If UsuarioBanco = "ORACLE" Then
        SQL = " UPDATE   T" + UsuarioCodigo + "_LivSaidaRel  R SET" + Chr(13)
        SQL = SQL + " R.Pdv = (SELECT E.Ecf" + Chr(13)
        SQL = SQL + "          FROM   VendaEcf E" + Chr(13)
        SQL = SQL + "          WHERE  R.Registro = E.Registro" + Chr(13)
        SQL = SQL + "          AND    R.Empresa = E.Empresa" + Chr(13)
        SQL = SQL + "         )" + Chr(13)
        SQL = SQL + "  WHERE  EXISTS(SELECT 1" + Chr(13)
        SQL = SQL + "                FROM   VendaEcf E" + Chr(13)
        SQL = SQL + "                WHERE  R.Registro = E.Registro" + Chr(13)
        SQL = SQL + "                AND    R.Empresa = E.Empresa" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        SQL = SQL + "  AND    R.Especie = 'MR'" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivSaidaRel"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
            SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivSaidaRel (" + Chr(13)
            SQL = SQL + " Registro, " + Chr(13)
            SQL = SQL + " Empresa, " + Chr(13)
            SQL = SQL + " DataEmissao) " + Chr(13)
            SQL = SQL + " VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr("00000000") + ", " + Chr(13)                                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                            'Empresa
            SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ")"                                          'DataEmissao
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivSaidaRel_Rel   ON " + "T" + UsuarioCodigo + "_LivSaidaRel     (Registro)  TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivSaidaRel_Esp   ON " + "T" + UsuarioCodigo + "_LivSaidaRel     (Especie)   TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Ix_LivSaidaRel_Cfop  ON " + "T" + UsuarioCodigo + "_LivSaidaRel     (Cfop)      TABLESPACE INDICES COMPUTE STATISTICS"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE " + "T" + UsuarioCodigo + "_LivSaidaRel " + Chr(13)
    SQL = SQL + " WHERE (Registro,Cfop) NOT IN (SELECT Registro,Cfop FROM " + "T" + UsuarioCodigo + "_LivSaidaRel " + Chr(13)
    SQL = SQL + "                               " + PLstSel("W", ListaEmpresa, 2, "L", True, "Empresa") + Chr(13)
    SQL = SQL + "                               " + PLstSel("A", ListaCfop, 4, "L", True, "Cfop") + Chr(13)
    SQL = SQL + "                              )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Replace(Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), "?", TipoEmpresa), UCase(".RPT"), "") + ".RPT" = UCase("LivSaidaCstC.Rpt") Then
            '********************************************************************************************************************
            Me.Caption = "Totalizando Cst"
            DoEvents
            '********************************************************************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSaidaCstRel"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSaidaCstRel AS" + Chr(13)
            SQL = SQL + " SELECT L.Registro," + Chr(13)
            SQL = SQL + "        L.Especie," + Chr(13)
            SQL = SQL + "        I.Cst," + Chr(13)
            SQL = SQL + "        SUM (I.BaseIcms)  AS BaseIcms," + Chr(13)
            SQL = SQL + "        SUM (I.Total)  AS Total," + Chr(13)
            SQL = SQL + "        SUM (I.ValorIcms)  AS ValorIcms" + Chr(13)
            SQL = SQL + " FROM (SELECT DISTINCT Registro,Especie FROM " + "T" + UsuarioCodigo + "_LivSaidaRel) L," + Chr(13)
            SQL = SQL + "      VendaPedidoItem I" + Chr(13)
            SQL = SQL + " WHERE L.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   L.Especie = 'NF'" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + "           L.Registro," + Chr(13)
            SQL = SQL + "           L.Especie," + Chr(13)
            SQL = SQL + "           I.Cst" + Chr(13)
            SQL = SQL + " UNION" + Chr(13)
            SQL = SQL + " SELECT L.Registro," + Chr(13)
            SQL = SQL + "        L.Especie," + Chr(13)
            SQL = SQL + "        I.Cst," + Chr(13)
            SQL = SQL + "        SUM (I.Total)  AS BaseIcms," + Chr(13)
            SQL = SQL + "        SUM (I.Total)  AS Total," + Chr(13)
            SQL = SQL + "        SUM (I.Total*Aliquota/100)  AS ValorIcms" + Chr(13)
            SQL = SQL + " FROM (SELECT DISTINCT Registro,Especie FROM " + "T" + UsuarioCodigo + "_LivSaidaRel) L," + Chr(13)
            SQL = SQL + "      VendaEcfCupomItem I" + Chr(13)
            SQL = SQL + " WHERE L.Registro = I.Registro" + Chr(13)
            SQL = SQL + " AND   L.Especie = 'MR'" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + "           L.Registro," + Chr(13)
            SQL = SQL + "           L.Especie," + Chr(13)
            SQL = SQL + "           I.Cst" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
    End If
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = Replace(Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), "?", TipoEmpresa), UCase(".RPT"), "") + ".RPT"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSaidaC.rpt") Then Sql_LivSaidaC
    If UCase(Rpt) = UCase("LivSaidaCi.rpt") Then Sql_LivSaidaCi
    If UCase(Rpt) = UCase("LivSaidaC_Ipi.rpt") Then Sql_LivSaidaC_Ipi
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSaidaC.rpt") Then
        '*************************************************************************************************************************
        RptSub = "LivSaidaResI.rpt"
        '*************************************************************************************************************************
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivSaidaResI.rpt") Then Sql_LivSaidaC_LivSaidaResI
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
        RptSub = "LivSaidaResII.rpt"
        '*************************************************************************************************************************
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivSaidaResII.rpt") Then Sql_LivSaidaC_LivSaidaResII
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSaidaCi.rpt") Then
        '*************************************************************************************************************************
        RptSub = "LivSaidaResII.rpt"
        '*************************************************************************************************************************
        Imprimir.SubreportToChange = RptSub
        If UCase(RptSub) = UCase("LivSaidaResII.rpt") Then Sql_LivSaidaCi_LivSaidaResII
        Imprimir.SQLQuery = SQL
        Imprimir.SubreportToChange = ""
        '*************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdImprimir.Enabled = False
    CmdFiltrar.Enabled = True
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSaidaC()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSaidaRel.Registro," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Empresa," + Chr(13)
    SQL = SQL + "         LivSaidaRel.DataEmissao," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Especie," + Chr(13)
    SQL = SQL + "         LivSaidaRel.NumeracaoInicial," + Chr(13)
    SQL = SQL + "         LivSaidaRel.NumeracaoFinal," + Chr(13)
    SQL = SQL + "         LivSaidaRel.TipoMovimento," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Cfop," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Uf," + Chr(13)
    SQL = SQL + "         LivSaidaRel.ValorContabil," + Chr(13)
    SQL = SQL + "         LivSaidaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.IsentaSIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.ComPlemento," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Observacao," + Chr(13)
    SQL = SQL + "         LivSaidaRel.VrIcmsSt," + Chr(13)
    SQL = SQL + "         LivSaidaRel.TipoPdv," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Pdv," + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "         WorkEmpObs.UltPagina" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaidaRel LivSaidaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs" + Chr(13)
    SQL = SQL + " WHERE LivSaidaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivSaidaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivSaidaRel.Empresa Asc," + Chr(13)
    SQL = SQL + "     LivSaidaRel.DataEmissao Asc," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Registro Asc," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Cfop Asc," + Chr(13)
    SQL = SQL + "     LivSaidaRel.AliquotaIcms Asc" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSaidaC_LivSaidaResI()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     LivSaidaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Uf," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivSaidaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.IsentaSIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivSaidaRel.VrIcmsSt" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaidaRel LivSaidaRel" + Chr(13)
    SQL = SQL + " ORDER BY LivSaidaRel.Uf Asc" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSaidaC_LivSaidaResII()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSaidaRel.Empresa," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Cfop," + Chr(13)
    SQL = SQL + "         LivSaidaRel.ValorContabil," + Chr(13)
    SQL = SQL + "         LivSaidaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.IsentaSIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "         LivSaidaRel.VrIcmsSt" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaidaRel LivSaidaRel" + Chr(13)
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub Sql_LivSaidaCi()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     LivSaidaRel.Registro," + Chr(13)
    SQL = SQL + "     LivSaidaRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Especie," + Chr(13)
    SQL = SQL + "     LivSaidaRel.NumeracaoInicial," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Serie," + Chr(13)
    SQL = SQL + "     LivSaidaRel.TipoMovimento," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Uf," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivSaidaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Observacao," + Chr(13)
    SQL = SQL + "     LivSaidaRel.RegFiscal," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Destinatario," + Chr(13)
    SQL = SQL + "     LivSaidaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Decreto," + Chr(13)
    SQL = SQL + "     LivSaidaRel.VrIcmsSt," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CADDESTINATARIO.NomeFat," + Chr(13)
    SQL = SQL + "     CADDESTINATARIO.IeRg," + Chr(13)
    SQL = SQL + "     CADDESTINATARIO.CnpjCpf," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + "     FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaidaRel LivSaidaRel," + Chr(13)
    SQL = SQL + "          " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "          " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "          " + UsuarioOracle + ".CadDestinatario CadDestinatario," + Chr(13)
    SQL = SQL + "          " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivSaidaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivSaidaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivSaidaRel.Destinatario = CADDESTINATARIO.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSaidaCi_LivSaidaResII()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     LivSaidaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivSaidaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.IsentASIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "     LivSaidaRel.ImpostoIpi" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaidaRel LivSaidaRel" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivSaidaRel.Cfop ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSaidaC_Ipi()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSaidaRel.Registro," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Empresa," + Chr(13)
    SQL = SQL + "         LivSaidaRel.DataEmissao," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Especie," + Chr(13)
    SQL = SQL + "         LivSaidaRel.NumeracaoInicial," + Chr(13)
    SQL = SQL + "         LivSaidaRel.NumeracaoFinal," + Chr(13)
    SQL = SQL + "         LivSaidaRel.TipoMovimento," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Cfop," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Uf," + Chr(13)
    SQL = SQL + "         LivSaidaRel.ValorContabil," + Chr(13)
    SQL = SQL + "         LivSaidaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.IsentaSIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.OutrasIcms," + Chr(13)
    SQL = SQL + "         LivSaidaRel.ComPlemento," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Observacao," + Chr(13)
    SQL = SQL + "         LivSaidaRel.VrIcmsSt," + Chr(13)
    SQL = SQL + "         LivSaidaRel.TipoPdv," + Chr(13)
    SQL = SQL + "         LivSaidaRel.Pdv," + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "         WorkEmpObs.UltPagina" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSaidaRel LivSaidaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs" + Chr(13)
    SQL = SQL + " WHERE LivSaidaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivSaidaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivSaidaRel.Empresa Asc," + Chr(13)
    SQL = SQL + "     LivSaidaRel.DataEmissao Asc," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Registro Asc," + Chr(13)
    SQL = SQL + "     LivSaidaRel.Cfop Asc," + Chr(13)
    SQL = SQL + "     LivSaidaRel.AliquotaIcms Asc" + Chr(13)
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub



