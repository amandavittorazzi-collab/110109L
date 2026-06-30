VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCapRelChequeEmitido 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório de Cheques Emitidos"
   ClientHeight    =   6510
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
   Icon            =   "FrmCapRelChequeEmitido.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6465
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11404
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
      Begin VB.CommandButton CmdImpOk 
         Height          =   450
         Left            =   420
         Picture         =   "FrmCapRelChequeEmitido.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   5820
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   3090
         Picture         =   "FrmCapRelChequeEmitido.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   5820
         Width           =   1800
      End
      Begin Threed.SSFrame FraCod 
         Height          =   1965
         Left            =   540
         TabIndex        =   1
         Top             =   1950
         Width           =   4365
         _Version        =   65536
         _ExtentX        =   7699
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
         Begin VB.TextBox TxtPreIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1395
            MaxLength       =   10
            TabIndex        =   19
            Top             =   1500
            Width           =   1150
         End
         Begin VB.TextBox TxtPreFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   21
            Top             =   1500
            Width           =   1150
         End
         Begin VB.TextBox TxtPgDocIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1395
            MaxLength       =   10
            TabIndex        =   15
            Top             =   1200
            Width           =   1150
         End
         Begin VB.TextBox TxtPgDocFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   17
            Top             =   1200
            Width           =   1150
         End
         Begin VB.TextBox TxtProcIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1395
            MaxLength       =   10
            TabIndex        =   3
            Top             =   300
            Width           =   1150
         End
         Begin VB.TextBox TxtProcFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   5
            Top             =   300
            Width           =   1150
         End
         Begin VB.TextBox TxtPagamentoFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   13
            Top             =   900
            Width           =   1150
         End
         Begin VB.TextBox TxtPagamentoIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1400
            MaxLength       =   10
            TabIndex        =   11
            Top             =   900
            Width           =   1150
         End
         Begin VB.TextBox TxtBancoFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   9
            Top             =   600
            Width           =   1150
         End
         Begin VB.TextBox TxtBancoIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1400
            MaxLength       =   10
            TabIndex        =   7
            Top             =   600
            Width           =   1150
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Pré-Datado :"
            Height          =   210
            Left            =   90
            TabIndex        =   18
            Top             =   1530
            Width           =   900
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   20
            Top             =   1530
            Width           =   120
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Doc.Pagamento:"
            Height          =   195
            Left            =   90
            TabIndex        =   14
            Top             =   1230
            Width           =   1200
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   16
            Top             =   1230
            Width           =   120
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Processo :"
            Height          =   195
            Left            =   90
            TabIndex        =   2
            Top             =   330
            Width           =   750
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   4
            Top             =   330
            Width           =   120
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   12
            Top             =   930
            Width           =   120
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Pagamento :"
            Height          =   195
            Left            =   90
            TabIndex        =   10
            Top             =   930
            Width           =   900
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "À"
            Height          =   210
            Left            =   2805
            TabIndex        =   8
            Top             =   630
            Width           =   120
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Banco Pgto.:"
            Height          =   195
            Left            =   90
            TabIndex        =   6
            Top             =   630
            Width           =   930
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10980
         Top             =   5970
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
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   4000
         Left            =   7000
         Picture         =   "FrmCapRelChequeEmitido.frx":091E
         Stretch         =   -1  'True
         Top             =   1250
         Width           =   4000
      End
   End
End
Attribute VB_Name = "FrmCapRelChequeEmitido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SqlWhere As String
Dim SQLOrdem As String
Private Sub Form_Load()
    ServerOk = "OK"
    On Error Resume Next
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    '****************************************************************************************************************************
    TxtProcIni = "000001-01"
    '****************************************************************************************************************************
    TxtProcFin = "999999-99"
    '****************************************************************************************************************************
    SQL = "SELECT Min(Codigo) FROM CadBanco"
    SQL = SQL + Vinculo_GrupoEmpresa("WHERE", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtBancoIni = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Codigo) FROM CadBanco"
    SQL = SQL + Vinculo_GrupoEmpresa("WHERE", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtBancoFin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* PAGAMENTO ********************************************************************
    '****************************************************************************************************************************
    TxtPagamentoIni = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtPreIni = TxtPagamentoIni
    '****************************************************************************************************************************
    TxtPagamentoFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtPreFin = Format(CDate(TxtPagamentoIni) + 365, "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtPgDocIni = "000001"
    TxtPgDocFin = "999999"
End Sub
Private Sub Liberar_OK()
    If TxtProcIni = "" Then CmdImpOK.Enabled = False: TxtProcIni.SetFocus: Exit Sub
    If TxtProcFin = "" Then CmdImpOK.Enabled = False: TxtProcFin.SetFocus: Exit Sub
    If TxtBancoIni = "" Then CmdImpOK.Enabled = False: TxtBancoIni.SetFocus: Exit Sub
    If TxtBancoFin = "" Then CmdImpOK.Enabled = False: TxtBancoFin.SetFocus: Exit Sub
    If TxtPagamentoIni = "" Then CmdImpOK.Enabled = False: TxtPagamentoIni.SetFocus: Exit Sub
    If TxtPagamentoFin = "" Then CmdImpOK.Enabled = False: TxtPagamentoFin.SetFocus: Exit Sub
    If TxtPreIni = "" Then CmdImpOK.Enabled = False: TxtPreIni.SetFocus: Exit Sub
    If TxtPreFin = "" Then CmdImpOK.Enabled = False: TxtPreFin.SetFocus: Exit Sub
    If TxtPgDocIni = "" Then CmdImpOK.Enabled = False: TxtPgDocIni.SetFocus: Exit Sub
    If TxtPgDocFin = "" Then CmdImpOK.Enabled = False: TxtPgDocFin.SetFocus: Exit Sub
    CmdImpOK.Enabled = True
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CapRelChequeEmitido.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Cheques Emitidos - Processos"
    '****************************************************************************************************************************
    DataIni = Right(TxtPagamentoIni, 4) + ", " + Mid(TxtPagamentoIni, 4, 2) + ", " + Left(TxtPagamentoIni, 2) + ") "
    DataFim = Right(TxtPagamentoFin, 4) + ", " + Mid(TxtPagamentoFin, 4, 2) + ", " + Left(TxtPagamentoFin, 2) + ") "
    Imprimir.SelectionFormula = "{CapProcesso.PagamentoData} in Date(" + DataIni + " to Date(" + DataFim
    '****************************************************************************************************************************
    DataIni = Right(TxtPreIni, 4) + ", " + Mid(TxtPreIni, 4, 2) + ", " + Left(TxtPreIni, 2) + ") "
    DataFim = Right(TxtPreFin, 4) + ", " + Mid(TxtPreFin, 4, 2) + ", " + Left(TxtPreFin, 2) + ") "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CapProcesso.PreDataDo} in Date(" + DataIni + " to Date(" + DataFim
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CapProcesso.Processo} in " + Chr(34) + TxtProcIni + Chr(34) + " to " + Chr(34) + TxtProcFin + Chr(34)
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CapProcesso.PagamentoBanco} in " + Chr(34) + TxtBancoIni + Chr(34) + " to " + Chr(34) + TxtBancoFin + Chr(34)
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CapProcesso.Empresa} = " + Chr(34) + TblWorkEmp("Empresa") + Chr(34)
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CapProcesso.PagamentoDocumento} in " + Chr(34) + TxtPgDocIni + Chr(34) + " to " + Chr(34) + TxtPgDocFin + Chr(34)
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub OptClassificacao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
End Sub
Private Sub TxtProcIni_GotFocus()
    TxtProcIni.SelStart = 0
    TxtProcIni.SelLength = Len(TxtProcIni)
End Sub
Private Sub TxtProcIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProcIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtProcIni_LostFocus()
    If TxtProcIni <> "" Then
        MascTip = "######-##": MascCpo = TxtProcIni: Mascara: TxtProcIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtProcFin_GotFocus()
    TxtProcFin.SelStart = 0
    TxtProcFin.SelLength = Len(TxtProcFin)
End Sub
Private Sub TxtProcFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProcFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtProcFin_LostFocus()
    If TxtProcFin <> "" Then
        MascTip = "######-##": MascCpo = TxtProcFin: Mascara: TxtProcFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtForIni_GotFocus()
    TxtForIni.SelStart = 0
    TxtForIni.SelLength = Len(TxtForIni)
End Sub
Private Sub TxtForIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtForIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtForIni_LostFocus()
    If TxtForIni <> "" Then
        MascTip = "#####-#": MascCpo = TxtForIni: Mascara: TxtForIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtForFin_GotFocus()
    TxtForFin.SelStart = 0
    TxtForFin.SelLength = Len(TxtForFin)
End Sub
Private Sub TxtForFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtForFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtForFin_LostFocus()
    If TxtForFin <> "" Then
        MascTip = "#####-#": MascCpo = TxtForFin: Mascara: TxtForFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtCFIni_GotFocus()
    TxtCFIni.SelStart = 0
    TxtCFIni.SelLength = Len(TxtCFIni)
End Sub
Private Sub TxtCfIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCFIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCFIni_LostFocus()
    If Len(TxtCFIni) <> 0 Then
        MascTip = "#######": MascCpo = TxtCFIni: Mascara: TxtCFIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtCFFin_GotFocus()
    TxtCFFin.SelStart = 0
    TxtCFFin.SelLength = Len(TxtCFFin)
End Sub
Private Sub TxtCfFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCFFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCFFin_LostFocus()
    If Len(TxtCFFin) <> 0 Then
        MascTip = "#######": MascCpo = TxtCFFin: Mascara: TxtCFFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtBancoIni_GotFocus()
    TxtBancoIni.SelStart = 0
    TxtBancoIni.SelLength = Len(TxtBancoIni)
End Sub
Private Sub TxtBancoIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBancoIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtBancoIni_LostFocus()
    If TxtBancoIni <> "" Then
        MascTip = "###": MascCpo = TxtBancoIni: Mascara: TxtBancoIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtBancoFin_GotFocus()
    TxtBancoFin.SelStart = 0
    TxtBancoFin.SelLength = Len(TxtBancoFin)
End Sub
Private Sub TxtBancoFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBancoFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtBancoFin_LostFocus()
    If TxtBancoFin <> "" Then
        MascTip = "###": MascCpo = TxtBancoFin: Mascara: TxtBancoFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtPagamentoIni_GotFocus()
    TxtPagamentoIni.SelStart = 0
    TxtPagamentoIni.SelLength = Len(TxtPagamentoIni)
End Sub
Private Sub TxtPagamentoIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamentoIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPagamentoIni_LostFocus()
    If TxtPagamentoIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtPagamentoIni: Mascara: TxtPagamentoIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtPagamentoFin_GotFocus()
    TxtPagamentoFin.SelStart = 0
    TxtPagamentoFin.SelLength = Len(TxtPagamentoFin)
End Sub
Private Sub TxtPagamentoFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamentoFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPagamentoFin_LostFocus()
    If TxtPagamentoFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtPagamentoFin: Mascara: TxtPagamentoFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtPgDocIni_GotFocus()
    TxtPgDocIni.SelStart = 0
    TxtPgDocIni.SelLength = Len(TxtPgDocIni)
End Sub
Private Sub TxtPgDocIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPgDocIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPgDocIni_LostFocus()
    If TxtPgDocIni <> "" Then
        MascTip = "######": MascCpo = TxtPgDocIni: Mascara: TxtPgDocIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtPgDocFin_GotFocus()
    TxtPgDocFin.SelStart = 0
    TxtPgDocFin.SelLength = Len(TxtPgDocFin)
End Sub
Private Sub TxtPgDocFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPgDocFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPgDocFin_LostFocus()
    If TxtPgDocFin <> "" Then
        MascTip = "######": MascCpo = TxtPgDocFin: Mascara: TxtPgDocFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtPreIni_GotFocus()
    TxtPreIni.SelStart = 0
    TxtPreIni.SelLength = Len(TxtPreIni)
End Sub
Private Sub TxtPreIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPreIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPreIni_LostFocus()
    If TxtPreIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtPreIni: Mascara: TxtPreIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtPreFin_GotFocus()
    TxtPreFin.SelStart = 0
    TxtPreFin.SelLength = Len(TxtPreFin)
End Sub
Private Sub TxtPreFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPreFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPreFin_LostFocus()
    If TxtPreFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtPreFin: Mascara: TxtPreFin = MascRet
    End If
    Liberar_OK
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
