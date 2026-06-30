VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmArredondamento 
   Caption         =   "Tabela de Arredondamento"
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
   Icon            =   "FrmArredondamento.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6405
      Left            =   0
      TabIndex        =   0
      Top             =   -30
      Width           =   11475
      Begin VB.PictureBox CmdAntes 
         BackColor       =   &H8000000D&
         BorderStyle     =   0  'None
         FillStyle       =   0  'Solid
         Height          =   300
         Left            =   240
         Picture         =   "FrmArredondamento.frx":2B86
         ScaleHeight     =   300
         ScaleWidth      =   300
         TabIndex        =   3
         ToolTipText     =   "RemoverTodos da Seleção"
         Top             =   5880
         Width           =   300
      End
      Begin VB.PictureBox CmdProximo 
         BackColor       =   &H8000000D&
         BorderStyle     =   0  'None
         FillStyle       =   0  'Solid
         Height          =   300
         Left            =   600
         Picture         =   "FrmArredondamento.frx":2D50
         ScaleHeight     =   300
         ScaleWidth      =   300
         TabIndex        =   2
         ToolTipText     =   "Selecionar Todos"
         Top             =   5880
         Width           =   300
      End
      Begin VB.ListBox ListaArr 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5325
         Left            =   150
         TabIndex        =   1
         Top             =   360
         Width           =   11115
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   540
         Left            =   10680
         TabIndex        =   4
         ToolTipText     =   "Sair"
         Top             =   5760
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmArredondamento.frx":2F1A
      End
      Begin Threed.SSCommand CmdImprimir 
         Height          =   540
         Left            =   10020
         TabIndex        =   5
         ToolTipText     =   "Imprimir"
         Top             =   5760
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmArredondamento.frx":3234
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   630
         Left            =   5070
         Picture         =   "FrmArredondamento.frx":354E
         Stretch         =   -1  'True
         Top             =   5730
         Width           =   945
      End
   End
End
Attribute VB_Name = "FrmArredondamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Inicio As Double
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Inicio = 1
    Tabela
End Sub
Private Sub Tabela()
    ListaArr.Clear
    Ms = " +"
    For A = 1 To 10
        Ms = Ms + "------" + MFormat(A, "##") + "-----+"
    Next A
    ListaArr.AddItem (Ms)
    For A = Inicio To Inicio + 1000 Step 10
        Ms = " |"
        For B = A To A + 9
           Ms = Ms + MFormat(B / 100, "99#,##") + " " + MFormat(PrecoArredondado(B / 100), "99#,##") + "|"
        Next B
        ListaArr.AddItem (Ms)
    Next A
    Ms = " +"
    For A = 1 To 10
        Ms = Ms + "-------------+"
    Next A
    ListaArr.AddItem (Ms)
End Sub
Private Sub CmdAntes_Click()
    Inicio = Inicio - 1000
    If Inicio < 1 Then Inicio = 1
    Tabela
End Sub
Private Sub CmdProximo_Click()
    Inicio = Inicio + 1000
    If Inicio > 999000 Then Inicio = 999000
    Tabela
End Sub
Private Sub CmdImprimir_Click()
    Open "C:\Linner\Video" For Output As #1
    Print #1, String(142, "#")
    Print #1, MCenterSt("TABELA DE ARREDONDAMENTO DE VALORES PARA PREÇOS DE VENDA", 142)
    Print #1, String(142, "#")
    Print #1,
    For A = 0 To ListaArr.ListCount - 1
        Print #1, ListaArr.List(A)
    Next A
    Print #1, Chr(12)
    Close #1
    FrmReadMe.Show
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub


