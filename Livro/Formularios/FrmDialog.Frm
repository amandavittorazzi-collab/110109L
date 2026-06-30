VERSION 5.00
Begin VB.Form FrmDialog 
   BorderStyle     =   0  'None
   Caption         =   "FrmDialog.Caption"
   ClientHeight    =   4740
   ClientLeft      =   2715
   ClientTop       =   3420
   ClientWidth     =   5610
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Courier New"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4740
   ScaleWidth      =   5610
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton CmdDialog 
      Caption         =   "8"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   8
      Left            =   30
      TabIndex        =   7
      Top             =   3760
      Width           =   5500
   End
   Begin VB.CommandButton CmdDialog 
      Caption         =   "9"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   9
      Left            =   30
      TabIndex        =   8
      Top             =   4240
      Width           =   5500
   End
   Begin VB.CommandButton CmdDialog 
      Caption         =   "7"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   7
      Left            =   50
      TabIndex        =   6
      Top             =   3280
      Width           =   5500
   End
   Begin VB.CommandButton CmdDialog 
      Caption         =   "6"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   6
      Left            =   50
      TabIndex        =   5
      Top             =   2800
      Width           =   5500
   End
   Begin VB.CommandButton CmdDialog 
      Caption         =   "5"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   5
      Left            =   50
      TabIndex        =   4
      Top             =   2320
      Width           =   5500
   End
   Begin VB.CommandButton CmdDialog 
      Caption         =   "4"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   4
      Left            =   50
      TabIndex        =   3
      Top             =   1840
      Width           =   5500
   End
   Begin VB.CommandButton CmdDialog 
      Caption         =   "3"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   3
      Left            =   50
      TabIndex        =   2
      Top             =   1360
      Width           =   5500
   End
   Begin VB.CommandButton CmdDialog 
      Caption         =   "2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   2
      Left            =   50
      TabIndex        =   1
      Top             =   880
      Width           =   5500
   End
   Begin VB.CommandButton CmdDialog 
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Index           =   1
      Left            =   50
      TabIndex        =   0
      Top             =   400
      Width           =   5500
   End
   Begin VB.Label LblCaption 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LBLCAPTION"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   350
      Left            =   50
      TabIndex        =   9
      Top             =   30
      Width           =   5520
   End
End
Attribute VB_Name = "FrmDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Cpo As String
Dim Ms As String
Dim Linha As Integer
Dim MaxCpo As Integer
Private Sub Form_Load()
    Carregar
    Posisionar
End Sub
Private Sub Carregar()
    For A = 1 To 9
        CmdDialog(A).Visible = False
    Next A
    Ms = Transfer
    Transfer = ""
    Cpo = "": Linha = 0: MaxCpo = 0
    For A = 1 To Len(Ms)
        If Asc(Mid(Ms, A, 1)) = 13 Then
           If Len(Cpo) > MaxCpo Then MaxCpo = Len(Cpo)
           If Linha <> 0 Then
                CmdDialog(Linha).Caption = MMsn(Cpo, 2)
                CmdDialog(Linha).Visible = True
           Else
                LblCaption = MMsn(Cpo, 2)
           End If
           Cpo = ""
           If Linha = 7 Then Exit For
           Linha = Linha + 1
        Else
           Cpo = Cpo + Mid(Ms, A, 1)
        End If
    Next A
    If Len(Cpo) > MaxCpo Then MaxCpo = Len(Cpo)
    If Linha <> 0 Then
         CmdDialog(Linha).Caption = MMsn(Cpo, 2)
         CmdDialog(Linha).Visible = True
    Else
         LblCaption = MMsn(Cpo, 2)
    End If
End Sub
Private Sub Posisionar()
    LblCaption.Width = MaxCpo * 110
    For A = 1 To Linha
        CmdDialog(A).Width = MaxCpo * 110
    Next A
    Me.Height = Linha * 505 + 350
    Me.Width = MaxCpo * 110 + 100
    Move (MDIForm1.Width - Width) / 2, (MDIForm1.Height - Height) / 2
End Sub
Private Sub CmdDialog_Click(Index As Integer)
    Transfer = Index
    Unload Me
End Sub
