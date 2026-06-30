VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivTermo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Termo de Abertura e Encerramento"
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
   Icon            =   "FrmLivTermo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   5460
      Top             =   5580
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
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11192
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
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   6500
         Picture         =   "FrmLivTermo.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   5200
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   900
         Left            =   800
         Picture         =   "FrmLivTermo.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   5200
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4500
         Left            =   630
         TabIndex        =   1
         Top             =   330
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   7937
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
         Begin VB.TextBox TxtDataIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Microsoft Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   3000
            MaxLength       =   10
            TabIndex        =   9
            Top             =   2800
            Width           =   1200
         End
         Begin VB.TextBox TxtDataFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Microsoft Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   4920
            MaxLength       =   10
            TabIndex        =   11
            Top             =   2800
            Width           =   1200
         End
         Begin VB.TextBox TxtPagEncer 
            Alignment       =   2  'Center
            Height          =   375
            Left            =   7545
            TabIndex        =   21
            Top             =   3930
            Width           =   1455
         End
         Begin VB.TextBox TxtPagAbert 
            Alignment       =   2  'Center
            Height          =   375
            Left            =   5865
            TabIndex        =   19
            Top             =   3930
            Width           =   1455
         End
         Begin VB.TextBox TxtData 
            Alignment       =   2  'Center
            Height          =   375
            Left            =   3960
            MaxLength       =   10
            TabIndex        =   17
            Top             =   3930
            Width           =   1695
         End
         Begin VB.TextBox TxtQuant 
            Alignment       =   2  'Center
            Height          =   375
            Left            =   2880
            MaxLength       =   20
            TabIndex        =   15
            Top             =   3930
            Width           =   855
         End
         Begin VB.TextBox TxtNLivro 
            Alignment       =   2  'Center
            Height          =   375
            Left            =   1200
            MaxLength       =   20
            TabIndex        =   13
            Top             =   3930
            Width           =   1455
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   0
            Left            =   3200
            TabIndex        =   2
            Top             =   540
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "Abertura Entrada"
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
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   1
            Left            =   3200
            TabIndex        =   3
            Top             =   780
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   " Abertura Saída"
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
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   2
            Left            =   3200
            TabIndex        =   4
            Top             =   1050
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   " Abertura Apuração"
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
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   3
            Left            =   3200
            TabIndex        =   5
            Top             =   1320
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "Encerramento Entrada"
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
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   4
            Left            =   3200
            TabIndex        =   6
            Top             =   1560
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   " Encerramento Saída"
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
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   5
            Left            =   3200
            TabIndex        =   7
            Top             =   1830
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   " Encerramento Apuração"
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
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Período :"
            Height          =   210
            Left            =   2010
            TabIndex        =   8
            Top             =   2805
            Width           =   630
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   165
            Left            =   4500
            TabIndex        =   10
            Top             =   2800
            Width           =   105
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            Caption         =   "Pag.Termo Encer."
            Height          =   255
            Left            =   7545
            TabIndex        =   20
            Top             =   3690
            Width           =   1455
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            Caption         =   "Pag. Termo Abert."
            Height          =   255
            Left            =   5865
            TabIndex        =   18
            Top             =   3690
            Width           =   1455
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            Caption         =   "Data da Assinatura"
            Height          =   255
            Left            =   3960
            TabIndex        =   16
            Top             =   3690
            Width           =   1695
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            Caption         =   "Quant. Pg."
            Height          =   255
            Left            =   2880
            TabIndex        =   14
            Top             =   3690
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Informe o N° do livro"
            Height          =   255
            Left            =   1200
            TabIndex        =   12
            Top             =   3690
            Width           =   1455
         End
      End
   End
End
Attribute VB_Name = "FrmLivTermo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************************************************************
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '************************************************************************************************************************
    TxtDataIni = "01/01/" + Right(TblWorkEmp("Data"), 4)
    TxtDataFin = "31/12/" + Right(TblWorkEmp("Data"), 4)
    '************************************************************************************************************************
    Me.Show
End Sub
'****************************************************************************************************************************
Private Sub LimparCampos()
    TxtNLivro = ""
    TxtQuant = ""
    TxtData = ""
    TxtPagAbert = ""
    TxtPagEncer = ""
End Sub
'****************************************************************************************************************************
Private Sub OptTipo_Click(Index As Integer, Value As Integer)
    TxtNLivro.SetFocus
End Sub
'****************************************************************************************************************************
Private Sub TxtNLivro_GotFocus()
    TxtNLivro.SelStart = 0
    TxtNLivro.SelLength = Len(TxtNLivro)
    TxtNLivro.BackColor = &H80000016
End Sub
Private Sub TxtNLivro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNLivro_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtNLivro_LostFocus()
    TxtNLivro.BackColor = &H80000005
    If Len(TxtNLivro) <> 0 Then
        MascTip = "###": MascCpo = TxtNLivro: Mascara: TxtNLivro = MascRet
    End If
End Sub
'****************************************************************************************************************************
Private Sub TxtData_GotFocus()
    If TxtData = "" Then TxtData = TblWorkEmp("Data")
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
'****************************************************************************************************************************
Private Sub TxtQuant_GotFocus()
    TxtQuant.SelStart = 0
    TxtQuant.SelLength = Len(TxtQuant)
    TxtQuant.BackColor = &H80000016
End Sub
Private Sub TxtQuant_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQuant_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtQuant_LostFocus()
    TxtQuant.BackColor = &H80000005
    If Len(TxtQuant) <> 0 Then
        MascTip = "###": MascCpo = TxtQuant: Mascara: TxtQuant = MascRet
    End If
End Sub
'****************************************************************************************************************************
Private Sub TxtPagAbert_GotFocus()
    TxtPagAbert.SelStart = 0
    TxtPagAbert.SelLength = Len(TxtPagAbert)
    TxtPagAbert.BackColor = &H80000016
End Sub
Private Sub TxtPagAbert_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPagAbert_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPagAbert_LostFocus()
    TxtPagAbert.BackColor = &H80000005
    If Len(TxtPagAbert) <> 0 Then
        MascTip = "###": MascCpo = TxtPagAbert: Mascara: TxtPagAbert = MascRet
    End If
End Sub
'****************************************************************************************************************************
Private Sub TxtPagEncer_GotFocus()
    TxtPagEncer.SelStart = 0
    TxtPagEncer.SelLength = Len(TxtPagEncer)
    TxtPagEncer.BackColor = &H80000016
End Sub
Private Sub TxtPagEncer_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPagEncer_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtPagEncer_LostFocus()
    TxtPagEncer.BackColor = &H80000005
    If Len(TxtPagEncer) <> 0 Then
        MascTip = "###": MascCpo = TxtPagEncer: Mascara: TxtPagEncer = MascRet
    End If
End Sub
'****************************************************************************************************************************
Private Sub TxtDataIni_GotFocus()
    If TxtDataIni = "" Or Val(TxtDataIni) = 0 Then
        TxtDataIni = CStr(TblWorkEmp("Data"))
    End If
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
    TxtDataIni.BackColor = &H80000016
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataIni_LostFocus()
    TxtDataIni.BackColor = &H80000005
    If Len(TxtDataIni) <> 0 Then
        Set Foco = Me.TxtDataIni
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    If TxtDataFin = "" Or Val(TxtDataFin) = 0 Then
        TxtDataFin = CStr(TblWorkEmp("Data"))
    End If
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
    TxtDataFin.BackColor = &H80000016
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataFin_LostFocus()
    TxtDataFin.BackColor = &H80000005
    If Len(TxtDataFin) <> 0 Then
        Set Foco = Me.TxtDataFin
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
    End If
End Sub
'****************************************************************************************************************************
Private Sub CmdOk_Click()
   '************************************************************************************************************************
    If TxtNLivro = "" Then TxtNLivro.SetFocus: Exit Sub
    If TxtQuant = "" Then TxtQuant.SetFocus: Exit Sub
    If TxtData = "" Then TxtData.SetFocus: Exit Sub
    If TxtPagAbert = "" Then TxtPagAbert.SetFocus: Exit Sub
    If TxtPagEncer = "" Then TxtPagEncer.SetFocus: Exit Sub
    '************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs AS" + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa ," + MSqlStr(Format(TxtDataIni, "DD/MM/YYYY") + " A " + Format(TxtDataFin, "DD/MM/YYYY")) + " AS Periodo FROM DUAL"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpT" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpT( " + Chr(13)
    SQL = SQL + " NLivro     VARCHAR2(20) NOT NULL," + Chr(13)
    SQL = SQL + " QuantP     VARCHAR2(20) NOT NULL," + Chr(13)
    SQL = SQL + " Empresa    VARCHAR2(2) NOT NULL," + Chr(13)
    SQL = SQL + " DATA       DATE NOT NULL," + Chr(13)
    SQL = SQL + " RegEnt     VARCHAR2(30) NOT NULL," + Chr(13)
    SQL = SQL + " RegSai     VARCHAR2(30) NOT NULL," + Chr(13)
    SQL = SQL + " PagEnt     VARCHAR2(20)," + Chr(13)
    SQL = SQL + " PagSai     VARCHAR2(20)," + Chr(13)
    SQL = SQL + " PerIni     Date," + Chr(13)
    SQL = SQL + " PerFim     Date)" + Chr(13)
    SQL = SQL + " TABLESPACE DADOS" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " INSERT INTO " + Chr(13)
    SQL = SQL + "T" + UsuarioCodigo + "_WorkEmpT(" + Chr(13)
    SQL = SQL + " NLivro" + Chr(13)
    SQL = SQL + " ,QuantP" + Chr(13)
    SQL = SQL + " ,Empresa" + Chr(13)
    SQL = SQL + " ,Data" + Chr(13)
    SQL = SQL + " ,RegEnt" + Chr(13)
    SQL = SQL + " ,RegSai" + Chr(13)
    SQL = SQL + " ,PagEnt" + Chr(13)
    SQL = SQL + " ,PagSai" + Chr(13)
    SQL = SQL + " ,PerIni" + Chr(13)
    SQL = SQL + " ,PerFim)" + Chr(13)
    SQL = SQL + " Values" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + MSqlStr(TxtNLivro) + ", " + Chr(13)
    SQL = SQL + MSqlStr(TxtQuant) + ", " + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
    SQL = SQL + MSqlDat(TxtData) + Chr(13) + ", " + Chr(13)
    If OptTipo(2).Value = True Or OptTipo(5) = True Then
        SQL = SQL + MSqlStr("REGISTRO DE APURAÇÃO-MOD P9") + ", " + Chr(13)
    Else
        SQL = SQL + MSqlStr("REGISTRO DE ENTRADAS") + ", " + Chr(13)
    End If
    SQL = SQL + MSqlStr("REGISTRO DE SAÍDAS") + ", " + Chr(13)
    SQL = SQL + MSqlStr(MNull(TxtPagAbert)) + ", " + Chr(13)
    SQL = SQL + MSqlStr(MNull(TxtPagEncer)) + ", " + Chr(13)
    SQL = SQL + MSqlDat("01/01/" + Format(TblWorkEmp("Data"), "YYYY")) + ", " + Chr(13)
    SQL = SQL + MSqlDat("31/12/" + Format(TblWorkEmp("Data"), "YYYY")) + Chr(13)
    SQL = SQL + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If OptTipo(0).Value = True Then Rpt = "LivAberturaREJucesp.Rpt"
    If OptTipo(1).Value = True Then Rpt = "LivAberturaRSJucesp.Rpt"
    If OptTipo(2).Value = True Then Rpt = "LivAberturaRAJucesp.Rpt"
    If OptTipo(3).Value = True Then Rpt = "LivEncerramentoREJucesp.Rpt"
    If OptTipo(4).Value = True Then Rpt = "LivEncerramentoRSJucesp.Rpt"
    If OptTipo(5).Value = True Then Rpt = "LivEncerramentoRAJucesp.Rpt"
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivAberturaREJucesp.rpt") Then Sql_LivAberturaREJucesp
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivAberturaRSJucesp.rpt") Then Sql_LivAberturaRSJucesp
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivAberturaRAJucesp.rpt") Then SQL_LivAberturaRajucesp
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEncerramentoREJucesp.rpt") Then Sql_LivEncerramentoREJucesp
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEncerramentoRSJucesp.rpt") Then Sql_LivEncerramentoRSJucesp
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEncerramentoRAJucesp.rpt") Then Sql_LivEncerramentoRAJucesp
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivAberturaREJucesp()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     LivCadEmpresa.JuntAComErcial," + Chr(13)
    SQL = SQL + "     LivCadEmpresa.UltDataNire," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
    SQL = SQL + "     WorkEmpT.NLivro," + Chr(13)
    SQL = SQL + "     WorkEmpT.QuantP," + Chr(13)
    SQL = SQL + "     WorkEmpT.Data," + Chr(13)
    SQL = SQL + "     WorkEmpT.RegEnt," + Chr(13)
    SQL = SQL + "     WorkEmpT.Pagent," + Chr(13)
    SQL = SQL + "     Cep.Nome" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpT WorkEmpT," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".WorkEmp WorkEmp," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".LivCadEmpresa LivCadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE WorkEmp.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   WorkEmp.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Codigo = LivCadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Codigo = ContContador.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Codigo = WorkEmpT.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivAberturaRSJucesp()
        SQL = " SELECT " + Chr(13)
        SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
        SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
        SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
        SQL = SQL + "     LivCadEmpresa.JuntAComErcial," + Chr(13)
        SQL = SQL + "     LivCadEmpresa.UltDataNire," + Chr(13)
        SQL = SQL + "     ContContador.Contabilista," + Chr(13)
        SQL = SQL + "     ContContador.Crc," + Chr(13)
        SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
        SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
        SQL = SQL + "     WorkEmpT.NLivro," + Chr(13)
        SQL = SQL + "     WorkEmpT.QuantP," + Chr(13)
        SQL = SQL + "     WorkEmpT.Data," + Chr(13)
        SQL = SQL + "     WorkEmpT.RegSai," + Chr(13)
        SQL = SQL + "     WorkEmpT.Pagent," + Chr(13)
        SQL = SQL + "     Cep.Nome" + Chr(13)
        SQL = SQL + " FROM" + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpT WorkEmpT," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".WorkEmp WorkEmp," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".LivCadEmpresa LivCadEmpresa," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".Cep Cep" + Chr(13)
        SQL = SQL + " WHERE WorkEmp.Empresa = CadEmpresa.Codigo" + Chr(13)
        SQL = SQL + " AND   WorkEmp.Empresa = WorkEmpObs.Empresa" + Chr(13)
        SQL = SQL + " AND   CadEmpresa.Codigo = LivCadEmpresa.Codigo" + Chr(13)
        SQL = SQL + " AND   CadEmpresa.Codigo = ContContador.Empresa" + Chr(13)
        SQL = SQL + " AND   CadEmpresa.Codigo = WorkEmpT.Empresa" + Chr(13)
        SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub SQL_LivAberturaRajucesp()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     LivCadEmpresa.JuntAComErcial," + Chr(13)
    SQL = SQL + "     LivCadEmpresa.UltDataNire," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR," + Chr(13)
    SQL = SQL + "     WorkEmpT.NLivro," + Chr(13)
    SQL = SQL + "     WorkEmpT.QuantP," + Chr(13)
    SQL = SQL + "     WorkEmpT.Data," + Chr(13)
    SQL = SQL + "     WorkEmpT.RegEnt," + Chr(13)
    SQL = SQL + "     WorkEmpT.Pagent," + Chr(13)
    SQL = SQL + "     Cep.Nome" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpT WorkEmpT," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".WorkEmp WorkEmp," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".LivCadEmpresa LivCadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".ContContador ContContador," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep Cep" + Chr(13)
    SQL = SQL + " WHERE WorkEmp.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   WorkEmp.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Codigo = LivCadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Codigo = ContContador.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Codigo = WorkEmpT.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = Cep.Codigo" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEncerramentoREJucesp()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Codigo," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Nome," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Contabilidade," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Debite," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Credite," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Cfop," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Icms," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Pis," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Cofins," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Ipi," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Irrf," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Inss," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.LivrosIcms," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.IncideNtePisCofins," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Iss," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Fcp," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.FcpSt," + Chr(13)
    SQL = SQL + "     CadTipoMovimentoGr.Descricao" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".CadTipoMovimento CadTipoMovimento," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadTipoMovimentoGr CadTipoMovimentoGr" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo = CadTipoMovimentoGr.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo ASC," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Nome ASC," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Codigo ASC" + Chr(13)

End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEncerramentoRSJucesp()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Codigo," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Nome," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Contabilidade," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Debite," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Credite," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Cfop," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Icms," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Pis," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Cofins," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Ipi," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Irrf," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Inss," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.LivrosIcms," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.IncideNtePisCofins," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Iss," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Fcp," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.FcpSt," + Chr(13)
    SQL = SQL + "     CadTipoMovimentoGr.Descricao" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".CadTipoMovimento CadTipoMovimento," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadTipoMovimentoGr CadTipoMovimentoGr" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo = CadTipoMovimentoGr.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo ASC," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Nome ASC," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Codigo ASC" + Chr(13)

End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEncerramentoRAJucesp()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Codigo," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Nome," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Contabilidade," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Debite," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Credite," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Cfop," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Icms," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Pis," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Cofins," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Ipi," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Irrf," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Inss," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.LivrosIcms," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.IncideNtePisCofins," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Iss," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Fcp," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.FcpSt," + Chr(13)
    SQL = SQL + "     CadTipoMovimentoGr.Descricao" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".CadTipoMovimento CadTipoMovimento," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadTipoMovimentoGr CadTipoMovimentoGr" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo = CadTipoMovimentoGr.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Grupo ASC," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Nome ASC," + Chr(13)
    SQL = SQL + "     CadTipoMovimento.Codigo ASC" + Chr(13)

End Sub
'********************************************************************************************************************************
Private Sub CmdCancel_Click()
    Unload Me
End Sub

