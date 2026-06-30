VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmRelCadAssociado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação de Associados"
   ClientHeight    =   6510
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
   Icon            =   "FrmRelCadAssociado.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   11505
   Begin Threed.SSFrame SSFrame1 
      Height          =   6465
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11404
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
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   1020
         Left            =   400
         Picture         =   "FrmRelCadAssociado.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   5220
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   1020
         Left            =   6270
         Picture         =   "FrmRelCadAssociado.frx":12B4
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5220
         Width           =   5000
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   3855
         Left            =   400
         TabIndex        =   0
         Top             =   960
         Width           =   4845
         _Version        =   65536
         _ExtentX        =   8555
         _ExtentY        =   6800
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
         Begin VB.CommandButton CmdNenhum 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   2430
            Picture         =   "FrmRelCadAssociado.frx":15BE
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   1600
            Width           =   350
         End
         Begin VB.CommandButton CmdTodos 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   1980
            Picture         =   "FrmRelCadAssociado.frx":1788
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   1600
            Width           =   350
         End
         Begin VB.ListBox ListaSelecao 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1110
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   4
            Top             =   360
            Width           =   4500
         End
         Begin VB.ListBox ListaSelecionado 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1320
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   8
            Top             =   2400
            Width           =   4500
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "TIPO DE ASSOCIADOS SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   195
            Left            =   30
            TabIndex        =   7
            Top             =   2190
            Width           =   4800
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "TIPO DE ASSOCIADOS EXISTENTES"
            ForeColor       =   &H80000005&
            Height          =   195
            Left            =   30
            TabIndex        =   3
            Top             =   150
            Width           =   4800
         End
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   810
         Left            =   400
         TabIndex        =   1
         Top             =   120
         Width           =   4845
         _Version        =   65536
         _ExtentX        =   8546
         _ExtentY        =   1429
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   1
            Left            =   90
            TabIndex        =   2
            Top             =   300
            Width           =   1995
            _Version        =   65536
            _ExtentX        =   3528
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "Alfabético"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5490
         Top             =   5640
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
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3825
         Left            =   6500
         Picture         =   "FrmRelCadAssociado.frx":1952
         Stretch         =   -1  'True
         Top             =   450
         Width           =   4245
      End
   End
End
Attribute VB_Name = "FrmRelCadAssociado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Codigo As String
Dim Lista As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 5295
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    FrmCadAssociado.Hide
    Me.Show
    '******************************************************
    Screen.MousePointer = vbHourglass
    ListaSelecao.Clear
    ListaSelecionado.Clear
    '******************************************************
    SQL = " SELECT * FROM CadAssociadoTipo "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaSelecao.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '******************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdTodos_Click()
    For A = 0 To ListaSelecao.ListCount - 1
        ListaSelecionado.AddItem (ListaSelecao.List(A))
    Next A
    ListaSelecao.Clear
    ListaSelecionado.SetFocus
End Sub
Private Sub CmdNenhum_Click()
    For A = 0 To ListaSelecionado.ListCount - 1
        ListaSelecao.AddItem (ListaSelecionado.List(A))
    Next A
    ListaSelecionado.Clear
    ListaSelecao.SetFocus
End Sub
Private Sub ListaSelecao_DblClick()
    Lista = ListaSelecao
    If Lista = "" Then Exit Sub
    ListaSelecionado.AddItem (Lista)
    Dim CpoTmp(9999)
    AA = 0
    For A = 0 To ListaSelecao.ListCount - 1
        If ListaSelecao.List(A) <> Lista Then
            AA = AA + 1
            CpoTmp(AA) = ListaSelecao.List(A)
        End If
    Next A
    ListaSelecao.Clear
    For A = 1 To AA
        ListaSelecao.AddItem (CpoTmp(A))
    Next A
    ListaSelecao.SetFocus
End Sub
Private Sub ListaSelecionado_DblClick()
    Lista = ListaSelecionado
    If Lista = "" Then Exit Sub
    ListaSelecao.AddItem (Lista)
    Dim CpoTmp(9999)
    AA = 0
    For A = 0 To ListaSelecionado.ListCount - 1
        If ListaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            CpoTmp(AA) = ListaSelecionado.List(A)
        End If
    Next A
    ListaSelecionado.Clear
    For A = 1 To AA
        ListaSelecionado.AddItem (CpoTmp(A))
    Next A
    ListaSelecionado.SetFocus
End Sub
Private Sub CmdImpCancel_Click()
FrmCadAssociado.Show
Unload Me
End Sub
Private Sub CmdImpOK_Click()
'***********************************************************
If ListaSelecionado.ListCount = 0 Then
   MsgBox "Selecione pelo menos um Tipo de Associado ...", vbExclamation, "Atenção !!!"
   ListaSelecao.SetFocus
   Exit Sub
End If
'***********************************************************
Screen.MousePointer = vbHourglass
'***********************************************************
Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
'***********************************************************
If OptRel(1).Value = True Then Titulo = OptRel(1).Caption: Imprimir.ReportFileName = CaminhoRelatorio + "CadAssociado.Rpt"
If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
'***********************************************************
Imprimir.WindowTitle = "Relatório de Cadastro de Associados" + " - " + Titulo
'***********************************************************
Imprimir.SelectionFormula = ""
'***********************************************************
For A = 0 To ListaSelecionado.ListCount - 1
   If A <> 0 Then
       Imprimir.SelectionFormula = Imprimir.SelectionFormula + " OR "
   End If
   Imprimir.SelectionFormula = Imprimir.SelectionFormula + " {CadAssociado.Tipo} = " + Chr(34) + Left(ListaSelecionado.List(A), 1) + Chr(34)
Next A
'***********************************************************
Imprimir.Action = 1
Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
