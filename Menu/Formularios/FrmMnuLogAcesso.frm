VERSION 5.00
Begin VB.Form FrmMnuLogAcesso 
   Caption         =   "Verificação de Log de Acessos"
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
   Icon            =   "FrmMnuLogAcesso.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.CommandButton CmdImpOK 
      Caption         =   "&OK"
      Height          =   500
      Left            =   360
      TabIndex        =   4
      Top             =   5800
      Width           =   2000
   End
   Begin VB.CommandButton CmdImpCancel 
      Caption         =   "&Cancelar"
      Height          =   500
      Left            =   2450
      TabIndex        =   3
      Top             =   5800
      Width           =   2000
   End
   Begin VB.DriveListBox Drive1 
      Height          =   315
      Left            =   30
      TabIndex        =   2
      Top             =   0
      Width           =   4770
   End
   Begin VB.DirListBox Dir1 
      Height          =   5265
      Left            =   0
      TabIndex        =   1
      Top             =   360
      Width           =   4755
   End
   Begin VB.FileListBox File1 
      Height          =   6180
      Left            =   4800
      TabIndex        =   0
      Top             =   0
      Width           =   6630
   End
End
Attribute VB_Name = "FrmMnuLogAcesso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Caminho As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Drive1.Drive = "F:\"
    Dir1.Path = "F:\"
    Dir1.Path = "F:\Integrado\" + CaminhoOracle + "\Log\"
End Sub
Private Sub Dir1_Change()
    File1.Path = UCase(Dir1.Path)
End Sub
Private Sub Drive1_Change()
    Dir1.Path = Drive1.Drive
End Sub
Private Sub Dir1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
       Unload Me
    End If
End Sub
Private Sub File1_Click()
    Caminho = Dir1.Path + "\" + File1.FileName
End Sub
Private Sub File1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
       Unload Me
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Caminho
    Foco.SetFocus
End Sub
Private Sub CmdImpOK_Click()
   ' -----------------------------------------------------------------------------------------
    Arq = Caminho
   ' -----------------------------------------------------------------------------------------
    If ArquivExiste("C:\Arquivos de Programas\WindowsNT\Acessórios\Wordpad.exe") Then
       Editor = "C:\Arquivos de Programas\WindowsNT\Acessórios\Wordpad.exe"
    End If
    If ArquivExiste("C:\Arquivos de Programas\Windows NT\Acessórios\Wordpad.exe") Then
       Editor = "C:\Arquivos de Programas\Windows NT\Acessórios\Wordpad.exe"
    End If
    If ArquivExiste("C:\Program Files\Accessories\Wordpad.exe") Then
       Editor = "C:\Program Files\Accessories\Wordpad.exe"
    End If
    If ArquivExiste("C:\Arquivos de Programas\Acessórios\Wordpad.exe") Then
       Editor = "C:\Arquivos de Programas\Acessórios\Wordpad.exe"
    End If
    RetVal = Shell(Editor + " " + Arq, vbMaximizedFocus)
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
