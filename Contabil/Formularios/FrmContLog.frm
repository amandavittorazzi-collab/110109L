VERSION 5.00
Begin VB.Form FrmContLog 
   Caption         =   "Consulta das Ocorrências"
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
   Icon            =   "FrmContLog.frx":0000
   LinkTopic       =   "Form7"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.CommandButton CmdImpOK 
      Height          =   450
      Left            =   9360
      Picture         =   "FrmContLog.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   5850
      Width           =   1000
   End
   Begin VB.CommandButton CmdImpCancel 
      Height          =   450
      Left            =   10410
      Picture         =   "FrmContLog.frx":0BD4
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5850
      Width           =   1000
   End
   Begin VB.CommandButton CmdFiltrar 
      Height          =   450
      Left            =   8325
      Picture         =   "FrmContLog.frx":0EDE
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5850
      Width           =   1000
   End
   Begin VB.TextBox TxtLista 
      BeginProperty Font 
         Name            =   "Lucida Console"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5715
      Left            =   30
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   7
      Text            =   "FrmContLog.frx":17A8
      Top             =   120
      Width           =   11415
   End
   Begin VB.TextBox TxtDatFim 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   6900
      MaxLength       =   10
      TabIndex        =   3
      Top             =   6000
      Width           =   1200
   End
   Begin VB.TextBox TxtDatIni 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   5100
      MaxLength       =   10
      TabIndex        =   1
      Top             =   6000
      Width           =   1200
   End
   Begin VB.Label LblPeriodo 
      Alignment       =   2  'Center
      BackColor       =   &H000000FF&
      Caption         =   "Período : 01/01/2000 a 01/01/2000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   180
      TabIndex        =   8
      Top             =   6080
      Width           =   3150
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      Caption         =   "A"
      Height          =   210
      Left            =   6540
      TabIndex        =   2
      Top             =   6080
      Visible         =   0   'False
      Width           =   120
   End
   Begin VB.Label LblEmissao 
      AutoSize        =   -1  'True
      Caption         =   "Data :"
      Height          =   210
      Left            =   4470
      TabIndex        =   0
      Top             =   6080
      Width           =   420
   End
End
Attribute VB_Name = "FrmContLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    DataIni = MDataPri(TblWorkEmp("Data"))
    DataFin = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    TxtDataIni = DataIni
    TxtDataFin = DataFin
    '****************************************************************************************************************************
    '************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************************
    TxtLista = ""
    '************************************************************************************************************************
    SQL = "SELECT MIN(Data) AS DatMin, MAX(Data) AS DatMax FROM Ocor_ContLancamento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblPeriodo.Visible = True
    LblPeriodo = "Período : " + Format(TblCons("DatMin"), "DD/MM/YYYY") + " a " + Format(TblCons("DatMax"), "DD/MM/YYYY")
    TxtDatIni = Format(TblCons("DatMax"), "DD/MM/YYYY")
    TxtDatFim = Format(TblCons("DatMax"), "DD/MM/YYYY")
    Set TblCons = Nothing
    '************************************************************************************************************************
    Screen.MousePointer = 0
    '************************************************************************************************************************
    Me.Show
    '************************************************************************************************************************
End Sub
'************************************************************************************************************************
Private Sub ListaTabelas_Click()

End Sub
'************************************************************************************************************************
Private Sub TxtDatIni_GotFocus()
    TxtDatIni.SelStart = 0
    TxtDatIni.SelLength = Len(TxtDatIni)
    TxtDatIni.BackColor = &H80000016
End Sub
Private Sub TxtDatIni_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatIni_LostFocus()
    TxtDatIni.BackColor = &H80000005
    If Len(TxtDatIni) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDatIni: Mascara: TxtDatIni = MascRet
    End If
End Sub
Private Sub TxtDatFim_GotFocus()
    TxtDatFim.SelStart = 0
    TxtDatFim.SelLength = Len(TxtDatFim)
    TxtDatFim.BackColor = &H80000016
End Sub
Private Sub TxtDatFim_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatFim_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatFim_LostFocus()
    TxtDatFim.BackColor = &H80000005
    If Len(TxtDatFim) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDatFim: Mascara: TxtDatFim = MascRet
    End If
End Sub
Private Sub CmdFiltrar_Click()
    If TxtDatIni = "" Then TxtDatIni.SetFocus: Exit Sub
    If TxtDatFim = "" Then TxtDatFim.SetFocus: Exit Sub
   '************************************************************************************************************************
   Screen.MousePointer = vbHourglass
   '************************************************************************************************************************
   TxtLista = ""
   SQL = "SELECT * FROM Ocor_ContLancamento" + Chr(13)
   SQL = SQL + " WHERE TRUNC(DATA) BETWEEN " + MSqlDat(TxtDatIni) + " AND " + MSqlDat(TxtDatFim) + Chr(13)
   SQL = SQL + " ORDER BY DATA"
   Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = ""
            On Error Resume Next
            For A = 0 To 10
                If Mid(CStr(TblCons(A)), 3, 1) <> ":" And Mid(CStr(TblCons(A)), 5, 1) <> ":" Then
                    Ms = Ms + Trim(ReplaceAll(CStr(TblCons(A)), "  ", " ")) + " "
                End If
            Next A
            On Error GoTo 0
            TxtLista = TxtLista + Ms + vbCrLf
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    If TxtLista = "" Then Exit Sub
    Arq = PastaLinner + "Video"
    Open Arq For Output As #1
     
    '************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************************
    SQL = "SELECT * FROM Ocor_ContLancamento" + Chr(13)
    SQL = SQL + " WHERE TRUNC(DATA) BETWEEN " + MSqlDat(TxtDatIni) + " AND " + MSqlDat(TxtDatFim) + Chr(13)
    SQL = SQL + " ORDER BY DATA"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
     If Not (TblCons.EOF) Then
         TblCons.MoveFirst
         While Not (TblCons.EOF)
             Ms = ""
             On Error Resume Next
             For A = 0 To 10
                 If Mid(CStr(TblCons(A)), 3, 1) <> ":" And Mid(CStr(TblCons(A)), 5, 1) <> ":" Then
                     Ms = Ms + Trim(ReplaceAll(CStr(TblCons(A)), "  ", " ")) + " "
                 End If
             Next A
             On Error GoTo 0
             Print #1, Ms
             TblCons.MoveNext
         Wend
     End If
     Set TblCons = Nothing
     '************************************************************************************************************************
     Screen.MousePointer = 0
    Close #1
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "Notepad.Exe " + Arq, 1, 1
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '****************************************************************************************************************************
    ControlFormOk = False
    '****************************************************************************************************************************
End Sub



