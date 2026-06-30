VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmSelDataPeriodo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Selecione um período"
   ClientHeight    =   4320
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5745
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmSelDataPeriodo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4320
   ScaleWidth      =   5745
   Begin VB.CommandButton CmdOk 
      Caption         =   "&Ok"
      Height          =   700
      Left            =   30
      Picture         =   "FrmSelDataPeriodo.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3510
      Width           =   2850
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   700
      Left            =   2880
      Picture         =   "FrmSelDataPeriodo.frx":0BD4
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3510
      Width           =   2850
   End
   Begin VB.TextBox TxtDataFin 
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
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   4050
      TabIndex        =   3
      Top             =   285
      Width           =   1515
   End
   Begin VB.TextBox TxtDataIni 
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
      ForeColor       =   &H00004000&
      Height          =   285
      Left            =   990
      TabIndex        =   1
      Top             =   285
      Width           =   1515
   End
   Begin MSComCtl2.MonthView Calendario2 
      Height          =   2520
      Left            =   3225
      TabIndex        =   5
      Top             =   810
      Width           =   2385
      _ExtentX        =   4207
      _ExtentY        =   4445
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483643
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowToday       =   0   'False
      StartOfWeek     =   182779905
      TitleBackColor  =   255
      TrailingForeColor=   -2147483643
      CurrentDate     =   37060
   End
   Begin MSComCtl2.MonthView Calendario1 
      Height          =   2520
      Left            =   120
      TabIndex        =   4
      Top             =   810
      Width           =   2385
      _ExtentX        =   4207
      _ExtentY        =   4445
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483643
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowToday       =   0   'False
      StartOfWeek     =   182779905
      TitleBackColor  =   49152
      TrailingForeColor=   -2147483643
      CurrentDate     =   37085
   End
   Begin VB.Label LblDataFin 
      AutoSize        =   -1  'True
      Caption         =   "Data Final:"
      ForeColor       =   &H000000C0&
      Height          =   210
      Left            =   3225
      TabIndex        =   2
      Top             =   285
      Width           =   750
   End
   Begin VB.Label LblDataIni 
      AutoSize        =   -1  'True
      Caption         =   "Data Inicial:"
      ForeColor       =   &H00004000&
      Height          =   210
      Left            =   120
      TabIndex        =   0
      Top             =   285
      Width           =   810
   End
End
Attribute VB_Name = "FrmSelDataPeriodo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    '*** COLOCAR NO ModuloGeral ***
    'Global SelData AS Boolean
    'Global SelDataSimples AS Boolean
    '******************************
    Move (MDIForm1.Width - Me.Width) / 2 - 100, (MDIForm1.Height - Me.Height) / 2
    If SelDataIni = "" Then SelDataIni = CStr(MDataPri(TblWorkEmp("Data")))
    If SelDataFin = "" Then SelDataFin = CStr(TblWorkEmp("Data"))
    TxtDataIni = SelDataIni
    TxtDataFin = SelDataFin
    Calendario1.Value = CDate(SelDataIni)
    Calendario2.Value = CDate(SelDataFin)
    Transfer = ""
    If SelDataSimples = True Then
        Calendario2.Visible = False
        TxtDataFin.Visible = False
        LblDataFin.Visible = False
        Calendario1.Left = 1800
        TxtDataIni.Left = 2760
        LblDataIni.Left = 1800
        LblDataIni = "Data: "
        Me.Caption = "Selecione uma data"
    End If
End Sub
Private Sub CmdCancelar_Click()
    SelDataIni = CStr(MDataPri(TblWorkEmp("Data")))
    SelDataFin = CStr(TblWorkEmp("Data"))
    TxtDataIni = SelDataIni
    TxtDataFin = SelDataFin
    Transfer = ""
    Unload Me
End Sub
Private Sub CmdOK_Click()
    If CDate(TxtDataIni) > CDate(TxtDataFin) Then
        MsgBox UCase("Data Inicial não pode ser maior que Data Final"), vbCritical, "Atenção!"
        Calendario1.SetFocus
        Exit Sub
    End If
    MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
    MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
    Transfer = TxtDataIni + " " + TxtDataFin
    Unload Me
End Sub
'**************************************************************************************
Private Sub Calendario1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Sendkeys "{TAB}"
End Sub
Private Sub Calendario1_SelChange(ByVal StartDate As Date, ByVal EndDate As Date, Cancel As Boolean)
    SelDataIni = Format(Calendario1.Value, "DD/MM/YYYY")
    TxtDataIni = SelDataIni
    TxtDataIni.SetFocus
End Sub
'**************************************************************************************
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If SelDataSimples = True And KeyAscii = 13 Then
        KeyAscii = 0
        CmdOk.SetFocus
        Exit Sub
    End If
    If KeyAscii = 13 Then Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
    On Error Resume Next
    If MVal(TxtDataIni) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
        Calendario1.Value = CDate(TxtDataIni)
    Else
        Calendario1.SetFocus
    End If
End Sub
Private Sub Calendario2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Sendkeys "{TAB}"
End Sub
Private Sub Calendario2_SelChange(ByVal StartDate As Date, ByVal EndDate As Date, Cancel As Boolean)
    SelDataFin = Format(Calendario2.Value, "DD/MM/YYYY")
    TxtDataFin = SelDataFin
    TxtDataFin.SetFocus
End Sub
'**************************************************************************************
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 13 Then Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
    On Error Resume Next
    If MVal(TxtDataFin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        Calendario2.Value = CDate(TxtDataFin)
    Else
        Calendario2.SetFocus
    End If
End Sub
'**************************************************************************************

