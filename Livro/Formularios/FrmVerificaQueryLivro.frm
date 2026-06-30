VERSION 5.00
Begin VB.Form FrmVerificaQueryLivro 
   Caption         =   "Verificar Querys Executadas"
   ClientHeight    =   6435
   ClientLeft      =   60
   ClientTop       =   390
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
   Icon            =   "FrmVerificaQueryLivro.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6435
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6405
      Left            =   -60
      TabIndex        =   0
      Top             =   30
      Width           =   11475
      Begin VB.TextBox TxtQuery 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1845
         Left            =   180
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   14
         Text            =   "FrmVerificaQueryLivro.frx":030A
         Top             =   4440
         Width           =   11150
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   285
         Left            =   5040
         TabIndex        =   6
         Top             =   390
         Width           =   5220
      End
      Begin VB.CommandButton CmdLocalizar 
         Height          =   500
         Left            =   10320
         Picture         =   "FrmVerificaQueryLivro.frx":0310
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Localizar"
         Top             =   200
         Width           =   500
      End
      Begin VB.ListBox Lista 
         Height          =   3630
         Left            =   180
         TabIndex        =   8
         Top             =   750
         Width           =   11150
      End
      Begin VB.OptionButton OptQuery 
         Caption         =   "Geral"
         Height          =   285
         Index           =   3
         Left            =   4050
         TabIndex        =   12
         Top             =   420
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton OptQuery 
         Caption         =   "Update"
         Height          =   285
         Index           =   2
         Left            =   4050
         TabIndex        =   11
         Top             =   150
         Width           =   855
      End
      Begin VB.OptionButton OptQuery 
         Caption         =   "Delete"
         Height          =   285
         Index           =   1
         Left            =   3090
         TabIndex        =   10
         Top             =   420
         Width           =   855
      End
      Begin VB.OptionButton OptQuery 
         Caption         =   "Insert"
         Height          =   285
         Index           =   0
         Left            =   3090
         TabIndex        =   9
         Top             =   150
         Width           =   855
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   500
         Left            =   10860
         Picture         =   "FrmVerificaQueryLivro.frx":061A
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   200
         Width           =   500
      End
      Begin VB.TextBox TxtEntFin 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1980
         MaxLength       =   10
         TabIndex        =   4
         Top             =   180
         Width           =   1100
      End
      Begin VB.TextBox TxtEntIni 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   690
         MaxLength       =   10
         TabIndex        =   2
         Top             =   180
         Width           =   1100
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Palavra a Localizar :"
         Height          =   210
         Left            =   5010
         TabIndex        =   5
         Top             =   180
         Width           =   1470
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   195
         Left            =   1830
         TabIndex        =   3
         Top             =   210
         Width           =   105
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Data :"
         Height          =   210
         Left            =   210
         TabIndex        =   1
         Top             =   240
         Width           =   420
      End
   End
End
Attribute VB_Name = "FrmVerificaQueryLivro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    TxtEntIni = Format(Date, "DD/MM/YYYY")
    TxtEntFin = Format(Date, "DD/MM/YYYY")
    '*************************************************************************************
    Screen.MousePointer = vbHourglass
    '*************************************************************************************
    SQL = " DELETE Ocor_LogLivro" + Chr(13)
    SQL = SQL + " WHERE Data <" + MsqlDat(Date - 30)
    AbreTabela.SqlSELECT (SQL)
    '*************************************************************************************
    Screen.MousePointer = 0
    '*************************************************************************************
End Sub
'*************************************************************************************
Private Sub TxtEntIni_GotFocus()
    TxtEntIni.SelStart = 0
    TxtEntIni.SelLength = Len(TxtEntIni)
End Sub
Private Sub TxtEntIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEntIni_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEntIni: Mascara: TxtEntIni = MascRet
End Sub
Private Sub TxtEntFin_GotFocus()
    TxtEntFin.SelStart = 0
    TxtEntFin.SelLength = Len(TxtEntFin)
End Sub
Private Sub TxtEntFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEntFin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEntFin: Mascara: TxtEntFin = MascRet
End Sub
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
End Sub
Private Sub CmdLocalizar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       CmdLocalizar_Click
    End If
End Sub
Private Sub CmdLocalizar_Click()
    TxtQuery = ""
    Screen.MousePointer = vbHourglass
    Lista.Clear
    SQL = " SELECT * FROM Ocor_LogLivro" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(TxtEntIni, TxtEntFin) + Chr(13)
    If OptQuery(0).Value = True Then SQL = SQL + " AND   UPPER(SqlLog) LIKE '%INSERT%'" + Chr(13)
    If OptQuery(1).Value = True Then SQL = SQL + " AND   UPPER(SqlLog) LIKE '%DELETE%'" + Chr(13)
    If OptQuery(2).Value = True Then SQL = SQL + " AND   UPPER(SqlLog) LIKE '%UPDATE%'" + Chr(13)
    If TxtArquivo <> "" Then SQL = SQL + " AND   UPPER(SqlLog) LIKE '%" + TxtArquivo + "%'" + Chr(13)
    SQL = SQL + " ORDER BY Data,Hora"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Ms = Format(TblCons("Data"), "DD/MM/YYYY") + " "
            Ms = Ms + TblCons("Hora") + " "
            Ms = Ms + MLeftSt(TblCons("Usuario"), 25) + " "
            Ms = Ms + MLeftSt(TblCons("Maquina"), 25) + " "
            Ms = Ms + UCase(Replace(TblCons("SqlLog"), "`", "'"))
            Lista.AddItem (Ms)
            TblCons.MoveNext
       
       Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub Lista_Click()
    Clipboard.Clear
    Clipboard.SetText Mid(Lista.List(Lista.ListIndex), 77)
    RetVal = Shell("F:\Util\ClipBoardSql.Exe", vbMinimizedFocus)
   ' Set Chamada = CreateObject("Wscript.Shell")
   ' Chamada.Run "F:\Util\ClipBoardSql.Exe", 0, 1
    TxtQuery = Clipboard.GetText
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub






