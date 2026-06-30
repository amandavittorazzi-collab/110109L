VERSION 5.00
Begin VB.Form FrmCadProdutoDemonstrativo 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   " Formação de Custos , Vendas e Lucro Bruto"
   ClientHeight    =   6690
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   4035
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6690
   ScaleWidth      =   4035
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton CmdSair 
      Caption         =   "&Sair"
      Height          =   630
      Left            =   30
      Picture         =   "FrmCadProdutoDemonstrativo.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6060
      Width           =   3975
   End
   Begin VB.ListBox ListaDemontrativo 
      BackColor       =   &H00FAFAF1&
      BeginProperty Font 
         Name            =   "Lucida Console"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6000
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   3945
   End
End
Attribute VB_Name = "FrmCadProdutoDemonstrativo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Const SWPFLAGS = 3
Const SWPHWND_TOPMOST = -1
Const SWPHWND_NOTOPMOST = -2
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hb As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal f As Long) As Integer
Sub OnTop(FormHwnd, Flutua As Boolean)
    If Flutua = True Then
        Call SetWindowPos(FormHwnd, SWPHWND_TOPMOST, 0, 0, 0, 0, SWPFLAGS)
    Else
        Call SetWindowPos(FormHwnd, SWPHWND_NOTOPMOST, 0, 0, 0, 0, SWPFLAGS)
    End If
End Sub
Private Sub Form_Load()
    OnTop Me.hwnd, True
    Me.Height = 7035
    Me.Width = 4155
    Move (Screen.Width - Width) / 2 - 100, (Screen.Height - Height) / 2
End Sub
Private Sub CmdOk_Click()
    Me.Visible = False
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Me.Visible = False
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub


