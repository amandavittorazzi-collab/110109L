VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmRelFinSaldo 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Posição Bancária"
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
   Icon            =   "FrmRelFinSaldo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11245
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
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5430
         Top             =   5850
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
      Begin Threed.SSFrame FraCod 
         Height          =   2715
         Left            =   1110
         TabIndex        =   1
         Top             =   1230
         Width           =   4665
         _Version        =   65536
         _ExtentX        =   8229
         _ExtentY        =   4789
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
         Begin Threed.SSOption OptRel 
            Height          =   315
            Index           =   0
            Left            =   200
            TabIndex        =   6
            Top             =   600
            Width           =   1395
            _Version        =   65536
            _ExtentX        =   2461
            _ExtentY        =   556
            _StockProps     =   78
            Caption         =   "Padrão"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin VB.TextBox TxtBancoIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1395
            MaxLength       =   10
            TabIndex        =   3
            Top             =   1200
            Width           =   1150
         End
         Begin VB.TextBox TxtBancoFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3120
            MaxLength       =   10
            TabIndex        =   5
            Top             =   1200
            Width           =   1150
         End
         Begin Threed.SSOption OptRel 
            Height          =   315
            Index           =   1
            Left            =   2800
            TabIndex        =   7
            Top             =   600
            Width           =   1395
            _Version        =   65536
            _ExtentX        =   2461
            _ExtentY        =   556
            _StockProps     =   78
            Caption         =   "Garantia"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Banco :"
            Height          =   210
            Left            =   195
            TabIndex        =   2
            Top             =   1230
            Width           =   555
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   210
            Left            =   2805
            TabIndex        =   4
            Top             =   1230
            Width           =   90
         End
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   800
         Left            =   6300
         TabIndex        =   8
         ToolTipText     =   "Sair"
         Top             =   5400
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8811
         _ExtentY        =   1411
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmRelFinSaldo.frx":030A
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   800
         Left            =   120
         TabIndex        =   9
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5400
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8811
         _ExtentY        =   1411
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmRelFinSaldo.frx":0624
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   4560
         Left            =   7410
         Picture         =   "FrmRelFinSaldo.frx":093E
         Top             =   570
         Width           =   2310
      End
   End
End
Attribute VB_Name = "FrmRelFinSaldo"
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
    Me.Show: DoEvents
    DoEvents
    Analisar
End Sub
Private Sub Analisar()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    TxtBancoIni = "": TxtBancoFin = ""
    On Error Resume Next
    '********************************************* Banco ************************************************************************
    SQL = " SELECT MIN(Banco) FROM FinMovimento  WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND FinMovimento.OkEfetivado IS NOT NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtBancoIni = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT MAX(Banco) FROM FinMovimento  WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND FinMovimento.OkEfetivado IS NOT NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtBancoFin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Liberar_OK()
    If TxtBancoIni = "" Then CmdImpOK.Enabled = False: TxtBancoIni.SetFocus: Exit Sub
    If TxtBancoFin = "" Then CmdImpOK.Enabled = False: TxtBancoFin.SetFocus: Exit Sub
    CmdImpOK.Enabled = True
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    If OptRel(1).Value = True Then
        If CaminhoCliente = "BALAU" Then
            '********************************************************************************************************************
            SQL = "DELETE FinSaldoGarantia"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "INSERT INTO FinSaldoGarantia "
            MascTip = "##/##/###": MascCpo = TblWorkEmp("Data"): Mascara
            SQL = SQL + "SELECT FinSaldo.Banco, FinSaldo.Atual, FinSaldo.Banco, 0, 0, FinSaldo.Atual FROM FinSaldo, CadBanco "
            SQL = SQL + " WHERE "
            SQL = SQL + " FinSaldo.Banco = CadBanco.Codigo "
            SQL = SQL + " AND "
            SQL = SQL + " FinSaldo.Data = " + MascRetSql
            SQL = SQL + " AND "
            SQL = SQL + " FinSaldo.Banco BETWEEN " + AspTip + TxtBancoIni + AspTip + " AND " + AspTip + TxtBancoFin + AspTip
            SQL = SQL + "AND CadBanco.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " SELECT * FROM FinSaldoGarantia"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                While Not (TblCons.EOF)
                    SQL = " SELECT * FROM CadBanco "
                    SQL = SQL + "WHERE Codigo = " + AspTip + TblCons("Banco") + AspTip
                    SQL = SQL + "AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                    Set TblConsBanco = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsBanco.EOF) Then
                        SQL = "UPDATE FinSaldoGarantia SET "
                        SQL = SQL + " GarantiaBanco = " + AspTip + TblConsBanco("GarantiaBanco") + AspTip + ","
                        MascTip = "9999999#.##": MascCpo = TblConsBanco("Garantia"): Mascara
                        SQL = SQL + " Garantia = " + AspTip + "-" + Trim(MascRet) + AspTip
                        SQL = SQL + " WHERE Banco = " + AspTip + TblCons("Banco") + AspTip
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblConsBanco = Nothing
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT * FROM FinSaldoGarantia WHERE Banco <> GarantiaBanco"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                While Not (TblCons.EOF)
                    SQL = " SELECT Atual FROM FinSaldoGarantia"
                    SQL = SQL + " WHERE Banco = " + AspTip + TblCons("GarantiaBanco") + AspTip
                    Set TblConsBanco = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsBanco.EOF) Then
                        SQL = "UPDATE FinSaldoGarantia SET "
                        MascTip = "9999999#.##": MascCpo = TblConsBanco("Atual"): Mascara
                        SQL = SQL + " SaldoGarantia = " + AspTip + MascRet + AspTip
                        SQL = SQL + " WHERE Banco = " + AspTip + TblCons("Banco") + AspTip
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        SQL = "UPDATE FinSaldoGarantia SET "
                        SQL = SQL + " Final = Atual + Garantia - SaldoGarantia "
                        SQL = SQL + " WHERE Banco = " + AspTip + TblCons("Banco") + AspTip
                        AbreTabela.SqlSELECT (SQL)
                        Set TblConsBanco = Nothing
                        '********************************************************************************************************
                        SQL = "DELETE FinSaldoGarantia "
                        SQL = SQL + " WHERE Banco = " + AspTip + TblCons("GarantiaBanco") + AspTip
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                    End If
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
            Imprimir.ReportFileName = CaminhoRelatorio + "FinSaldoGarantia.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
            Imprimir.WindowTitle = Me.Caption
            Imprimir.Action = 1
            Screen.MousePointer = 0
            Exit Sub
        Else
            Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
            Imprimir.ReportFileName = CaminhoRelatorio + "FinSaldoGarantia.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
            Imprimir.WindowTitle = Me.Caption
            '********************************************************************************************************************
            TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
            DataIni = Right(TxtData, 4) + ", " + Mid(TxtData, 4, 2) + ", " + Left(TxtData, 2) + ") "
            DataFim = Right(TxtData, 4) + ", " + Mid(TxtData, 4, 2) + ", " + Left(TxtData, 2) + ") "
            Imprimir.SelectionFormula = "{FinSaldo.Data} in Date(" + DataIni + " to Date(" + DataFim
            '********************************************************************************************************************
            Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{FinSaldo.Banco} in " + Chr(34) + TxtBancoIni + Chr(34) + " to " + Chr(34) + TxtBancoFin + Chr(34)
            Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CadBanco.Empresa} = " + Chr(34) + TblWorkEmp("Empresa") + Chr(34)
            '********************************************************************************************************************
            Imprimir.Action = 1
            Screen.MousePointer = 0
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "FinSaldo.rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    DataIni = Right(TxtData, 4) + ", " + Mid(TxtData, 4, 2) + ", " + Left(TxtData, 2) + ") "
    DataFim = Right(TxtData, 4) + ", " + Mid(TxtData, 4, 2) + ", " + Left(TxtData, 2) + ") "
    Imprimir.SelectionFormula = "{FinSaldo.Data} in Date(" + DataIni + " to Date(" + DataFim
    '****************************************************************************************************************************
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{FinSaldo.Banco} in " + Chr(34) + TxtBancoIni + Chr(34) + " to " + Chr(34) + TxtBancoFin + Chr(34)
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND " + "{CadBanco.Empresa} = " + Chr(34) + TblWorkEmp("Empresa") + Chr(34)
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtBancoIni_LostFocus()
    If TxtBancoIni <> "" Then
        MascTip = "###": MascCpo = TxtBancoIni: Mascara: TxtBancoIni = MascRet
    End If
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtBancoFin_LostFocus()
    If TxtBancoFin <> "" Then
        MascTip = "###": MascCpo = TxtBancoFin: Mascara: TxtBancoFin = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
