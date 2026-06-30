VERSION 5.00
Begin VB.Form FrmCaminho 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Caminho"
   ClientHeight    =   3780
   ClientLeft      =   12765
   ClientTop       =   5640
   ClientWidth     =   6195
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmCaminho.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   6195
   Begin VB.CommandButton CmdCanc 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4320
      TabIndex        =   5
      Top             =   3240
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4335
      Left            =   0
      TabIndex        =   0
      Top             =   -120
      Width           =   6735
      Begin VB.CommandButton CmdOk 
         Caption         =   "Ok"
         Height          =   375
         Left            =   2520
         TabIndex        =   4
         Top             =   3360
         Width           =   1695
      End
      Begin VB.TextBox TxtCamFim 
         Height          =   375
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   2880
         Width           =   5895
      End
      Begin VB.DirListBox DirSecDir 
         Height          =   1770
         Left            =   120
         TabIndex        =   2
         Top             =   960
         Width           =   5895
      End
      Begin VB.DriveListBox DrPrDir 
         Height          =   330
         Left            =   120
         TabIndex        =   1
         Top             =   480
         Width           =   5895
      End
   End
End
Attribute VB_Name = "FrmCaminho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Caminho As String
Private Sub Form_Load()
    Me.Height = 4365
    Me.Width = 6405
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    TxtCamFim = UCase(DirSecDir.Path)
    Me.Show
End Sub
Private Sub DrPrDir_Change()
    On Error GoTo 1000
    DirSecDir.Path = DrPrDir.Drive
    GoTo 15
1000
    MsgBox "Caminho não disponivel ou não encontrado. Verifique!", vbInformation, "Atenção !!!"
    DrPrDir.Drive = Caminho
    DirSecDir.Path = Caminho
    Exit Sub
15
End Sub
Private Sub DirSecDir_Change()
    Caminho = DirSecDir.Path
    TxtCamFim = UCase(DirSecDir.Path)
    CmdOk.SetFocus
End Sub
Private Sub TxtCamFim_Change()
     TxtCamFim = MMsn(TxtCamFim, 1)
End Sub
Private Sub CmdOk_Click()
    If TxtCamFim = "" Then
        MsgBox "Escolha um Caminho!", vbInformation
        Exit Sub
    End If
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    If Right(TxtCamFim, 1) <> "\" Then
        Foco = TxtCamFim + "\" + CaminhoGeraTxt
    Else
        Foco = TxtCamFim + CaminhoGeraTxt
    End If
    Foco.SetFocus
    CmdCanc_Click
End Sub
Private Sub CmdCanc_Click()
    Unload Me
End Sub

