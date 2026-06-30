VERSION 5.00
Begin VB.Form FrmVinculoEmpresaLoop 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Vinculo de Empresas"
   ClientHeight    =   3390
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4680
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmVinculoEmpresaLoop.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3390
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdOk 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   60
      TabIndex        =   1
      Top             =   2820
      Width           =   4575
   End
   Begin VB.Label LblMns 
      Alignment       =   2  'Center
      Caption         =   """EXISTE(M) REGISTRO(S)"""
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   2655
      Left            =   0
      TabIndex        =   0
      Top             =   60
      Width           =   4695
   End
End
Attribute VB_Name = "FrmVinculoEmpresaLoop"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2
    LblMns = "EXISTE(M) REGISTRO(S)" + Chr(13) + "COM LOJA ZERADA"
End Sub
Private Sub CmdOk_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    FrmVinculoEmpresa.Show
End Sub
