VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmRelFinExtrato 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Extrato de Movimentação Financeira"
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
   Icon            =   "FrmRelFinExtrato.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   6400
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11289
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
         Caption         =   "&OK"
         Height          =   1020
         Left            =   210
         Picture         =   "FrmRelFinExtrato.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   5200
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   1020
         Left            =   6120
         Picture         =   "FrmRelFinExtrato.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   5200
         Width           =   5000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   1335
         Left            =   6180
         TabIndex        =   1
         Top             =   3810
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8811
         _ExtentY        =   2355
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
         Begin VB.CheckBox ChkSintetico 
            Caption         =   "SAIR SINTÉTICO POR DOCUMENTO "
            ForeColor       =   &H00C00000&
            Height          =   250
            Left            =   255
            TabIndex        =   7
            Top             =   930
            Width           =   4500
         End
         Begin VB.CheckBox ChkTotal 
            Caption         =   "SUB-TOTALIZAR POR NUMERO DE DOCUMENTOS"
            ForeColor       =   &H000000C0&
            Height          =   250
            Left            =   255
            TabIndex        =   6
            Top             =   630
            Value           =   1  'Checked
            Width           =   4500
         End
         Begin VB.TextBox TxtDataFin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3525
            MaxLength       =   10
            TabIndex        =   5
            Top             =   225
            Width           =   1150
         End
         Begin VB.TextBox TxtDataIni 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1365
            MaxLength       =   10
            TabIndex        =   3
            Top             =   225
            Width           =   1150
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   210
            Left            =   2970
            TabIndex        =   4
            Top             =   225
            Width           =   90
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
            Height          =   210
            Left            =   225
            TabIndex        =   2
            Top             =   225
            Width           =   420
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5490
         Top             =   5910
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
      Begin Threed.SSFrame SSFrame2 
         Height          =   4875
         Left            =   150
         TabIndex        =   8
         Top             =   195
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8811
         _ExtentY        =   8599
         _StockProps     =   14
         Caption         =   "BANCOS COM LANÇAMENTOS EFETIVADOS"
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
         Begin VB.ListBox ListaBanco 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4155
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   10
            Top             =   630
            Width           =   4780
         End
         Begin VB.CheckBox ChkTodos 
            Caption         =   "Check1"
            Height          =   210
            Left            =   160
            TabIndex        =   9
            ToolTipText     =   "Marcar e Desmarcar Todos"
            Top             =   390
            Width           =   160
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "BANCOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000E&
            Height          =   255
            Left            =   120
            TabIndex        =   11
            Top             =   390
            Width           =   4785
         End
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3510
         Left            =   6960
         Picture         =   "FrmRelFinExtrato.frx":091E
         Stretch         =   -1  'True
         Top             =   270
         Width           =   3540
      End
   End
End
Attribute VB_Name = "FrmRelFinExtrato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SqlWhere As String
Dim SQLOrdem As String
Dim DataEfetivar As String
Private Sub Form_Load()
    ServerOk = "OK"
    On Error Resume Next
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show: DoEvents
    DoEvents
    Analisar
    Liberar_OK
    '****************************************************************************************************************************
    If TabelaExiste("FinMovimentoEfetivar") Then
        SQL = " SELECT DataEfetivar FROM FinMovimentoEfetivar"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        DataEfetivar = TblCons(0)
        Set TblCons = Nothing
    Else
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + CaminhoOracle + "." + UCase("FinMovimentoEfetivar") + Chr(13)
        SQL = SQL + "(DataEfetivar  VARCHAR2(1))" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE PUBLIC SYNONYM " + UCase("FinMovimentoEfetivar") + " FOR " + CaminhoOracle + "." + UCase("FinMovimentoEfetivar")
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Hide
1000
        DataEfetivar = UCase(InputBox("1 - DATA LANÇAMENTO" + Chr(13) + "2 - DATA DE EFETIVAÇÃO" + Chr(13) + "3 - DATA CONCILIAÇÃO" + Chr(13) + Chr(13) + "CODIGO PARA O TIPO DE DATA DOS SALDOS ?", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
        '************************************************************************************************************************
        If Not (DataEfetivar = "1" Or DataEfetivar = "2" Or DataEfetivar = "3") Then GoTo 1000
        SQL = "INSERT INTO FinMovimentoEfetivar (DataEfetivar) VALUES (" + MSqlStr(DataEfetivar) + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Show: DoEvents
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If DataEfetivar = "1" Then DataEfetivar = "Data"
    If DataEfetivar = "2" Then DataEfetivar = "Efetivar"
    If DataEfetivar = "3" Then DataEfetivar = "Conciliado"
    '****************************************************************************************************************************
End Sub
Private Sub Analisar()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    TxtDataIni = "": TxtDataFin = ""
    TxtBancoIni = "": TxtBancoFin = ""
    On Error Resume Next
    '********************************************* DATA *************************************************************************
    TxtDataIni = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    TxtDataFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '********************************************* Banco ************************************************************************
    ListaBanco.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Banco FROM FinMovimento " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   FinMovimento.OkEfetIvaDo IS NOT NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SQL = SQL + " GROUP BY Banco"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = " SELECT Nome,Conta FROM CadBanco " + Chr(13)
            SQL = SQL + " WHERE Codigo = " + AspTip + TblCons("Banco") + AspTip + Chr(13)
            Set TblConsEsp = AbreTabela.SqlSELECT(SQL)
            ListaBanco.AddItem (TblCons("Banco") + "-" + TblConsEsp("Nome") + " " + MNull(TblConsEsp("Conta")))
            Set TblConsEsp = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    Screen.MousePointer = 0
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaBanco.ListCount - 1
            ListaBanco.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaBanco.ListCount - 1
            ListaBanco.Selected(A) = True
        Next A
    End If
    ListaBanco.TopIndex = 0
    ListaBanco.ListIndex = -1
End Sub
Private Sub Liberar_OK()
    CmdImpOK.Enabled = False
    If TxtDataIni = "" Then CmdImpOK.Enabled = False: TxtDataIni.SetFocus: Exit Sub
    If TxtDataFin = "" Then CmdImpOK.Enabled = False: TxtDataFin.SetFocus: Exit Sub
    If PLstCount(ListaBanco) = 0 Then ListaBanco.SetFocus: Exit Sub
    CmdImpOK.Enabled = True
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FinSaldoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".FinSaldoRel AS" + Chr(13)
    SQL = SQL + " SELECT *  FROM FinSaldo" + Chr(13)
    SQL = SQL + " WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + PLstSel("A", ListaBanco, 3, "L", True, "Banco")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FinMovimentoRel"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".FinMovimentoRel AS" + Chr(13)
    SQL = SQL + " SELECT *  FROM FinMovimento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   " + DataEfetivar + " BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + PLstSel("A", ListaBanco, 3, "L", True, "Banco")
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    If UCase(DataEfetivar) <> UCase("Data") Then
        SQL = " UPDATE " + UsuarioOracle + ".FinMovimentoRel SET" + Chr(13)
        SQL = SQL + " Data = " + DataEfetivar
        AbreTabela.SqlSELECT (SQL)
    End If
   '****************************************************************************************************************************
    Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
    '****************************************************************************************************************************
    If ChkTotal.Value = 1 Then
        If ChkSintetico.Value = 0 Then
            Imprimir.ReportFileName = CaminhoRelatorio + "FinExtratoSub.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Else
            Imprimir.ReportFileName = CaminhoRelatorio + "FinExtratoSubDoc.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        End If
    Else
        Imprimir.ReportFileName = CaminhoRelatorio + "FinExtrato.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    End If
    Imprimir.WindowTitle = Me.Caption
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub

Private Sub ListaBanco_ItemCheck(Item As Integer)
   Liberar_OK
End Sub
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
    End If
    Liberar_OK
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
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
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
