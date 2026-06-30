VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmRelEstBalancete 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação de Balancetes de Estoques"
   ClientHeight    =   6405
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
   Icon            =   "FrmRelEstBalancete.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11192
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.OptionButton OptQtd 
         Caption         =   "Geral"
         Height          =   195
         Index           =   5
         Left            =   2500
         TabIndex        =   10
         Top             =   5500
         Width           =   1095
      End
      Begin VB.OptionButton OptQtd 
         Caption         =   "Negativos"
         Height          =   195
         Index           =   2
         Left            =   150
         TabIndex        =   7
         Top             =   5500
         Width           =   1095
      End
      Begin VB.OptionButton OptQtd 
         Caption         =   "Zerados e Positivos"
         Height          =   195
         Index           =   4
         Left            =   2500
         TabIndex        =   9
         Top             =   5300
         Width           =   1995
      End
      Begin VB.OptionButton OptQtd 
         Caption         =   "Zerados e Negativos"
         Height          =   195
         Index           =   3
         Left            =   2500
         TabIndex        =   8
         Top             =   5100
         Width           =   1995
      End
      Begin VB.OptionButton OptQtd 
         Caption         =   "Zerados"
         Height          =   195
         Index           =   1
         Left            =   150
         TabIndex        =   6
         Top             =   5300
         Width           =   1095
      End
      Begin VB.OptionButton OptQtd 
         Caption         =   "Positivos"
         Height          =   195
         Index           =   0
         Left            =   150
         TabIndex        =   5
         Top             =   5100
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1170
         MaxLength       =   10
         TabIndex        =   4
         Top             =   4750
         Width           =   1200
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10920
         Top             =   5340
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
      Begin Threed.SSFrame FraRelatorio 
         Height          =   4515
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   7964
         _StockProps     =   14
         Caption         =   "OPÇÕES DE RELATÓRIOS"
         ForeColor       =   128
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Font3D          =   1
         Begin VB.ListBox ListaRelatorio 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4020
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   450
         Left            =   2460
         TabIndex        =   12
         ToolTipText     =   "Sair"
         Top             =   5820
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3528
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmRelEstBalancete.frx":030A
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   450
         Left            =   150
         TabIndex        =   11
         ToolTipText     =   "Imprimir o Relatório"
         Top             =   5820
         Width           =   2000
         _Version        =   65536
         _ExtentX        =   3528
         _ExtentY        =   794
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmRelEstBalancete.frx":0624
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4560
         TabIndex        =   13
         Top             =   180
         Width           =   6855
         _Version        =   65536
         _ExtentX        =   12091
         _ExtentY        =   10821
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
         Begin VB.ListBox ListaGrupo 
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
            Height          =   1950
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   29
            Top             =   400
            Width           =   3000
         End
         Begin VB.ListBox ListaGrupoSelecionado 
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
            Height          =   1950
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   28
            Top             =   400
            Width           =   3000
         End
         Begin VB.ListBox ListaClasseSelecionado 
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
            Height          =   900
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   27
            Top             =   2550
            Width           =   3000
         End
         Begin VB.ListBox ListaClasse 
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
            Height          =   900
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   26
            Top             =   2550
            Width           =   3000
         End
         Begin VB.CommandButton CmdClasseTodos 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstBalancete.frx":093E
            Style           =   1  'Graphical
            TabIndex        =   25
            Top             =   2700
            Width           =   350
         End
         Begin VB.CommandButton CmdClasseNenhum 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstBalancete.frx":0B08
            Style           =   1  'Graphical
            TabIndex        =   24
            Top             =   3000
            Width           =   350
         End
         Begin VB.CommandButton CmdGrupoTodos 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstBalancete.frx":0CD2
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   1095
            Width           =   350
         End
         Begin VB.CommandButton CmdGrupoNenhum 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstBalancete.frx":0E9C
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   1395
            Width           =   350
         End
         Begin VB.CommandButton CmdEspecificacaoNenhum 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstBalancete.frx":1066
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   4050
            Width           =   350
         End
         Begin VB.CommandButton CmdEspecificacaoTodos 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstBalancete.frx":1230
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   3750
            Width           =   350
         End
         Begin VB.ListBox ListaEspecificacao 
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
            Height          =   900
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   19
            Top             =   3650
            Width           =   3000
         End
         Begin VB.ListBox ListaEspecificacaoSelecionado 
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
            Height          =   900
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   18
            Top             =   3650
            Width           =   3000
         End
         Begin VB.CommandButton CmdSetorNenhum 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstBalancete.frx":13FA
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   5200
            Width           =   350
         End
         Begin VB.CommandButton CmdSetorTodos 
            BackColor       =   &H8000000D&
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstBalancete.frx":15C4
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   4900
            Width           =   350
         End
         Begin VB.ListBox ListaSetor 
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
            Height          =   900
            Left            =   120
            Sorted          =   -1  'True
            TabIndex        =   15
            Top             =   4750
            Width           =   3000
         End
         Begin VB.ListBox ListaSetorSelecionado 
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
            Height          =   900
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   14
            Top             =   4750
            Width           =   3000
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   255
            Left            =   120
            Top             =   5760
            Visible         =   0   'False
            Width           =   6645
            _ExtentX        =   11721
            _ExtentY        =   450
            ForeColor       =   -2147483639
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "FrmRelEstBalancete.frx":178E
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "GRUPO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   38
            Top             =   200
            Width           =   3000
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   37
            Top             =   200
            Width           =   3000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   36
            Top             =   2350
            Width           =   3000
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "CLASSE"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   35
            Top             =   2350
            Width           =   3000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "ESPECIFICAÇÃO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   34
            Top             =   3450
            Width           =   3000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   33
            Top             =   3450
            Width           =   3000
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SETOR"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   120
            TabIndex        =   32
            Top             =   4550
            Width           =   3000
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   31
            Top             =   4550
            Width           =   3000
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00E3FDFB&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   30
            Top             =   5760
            Width           =   6615
         End
      End
      Begin VB.Label LblEmissao 
         Alignment       =   2  'Center
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   3120
         TabIndex        =   40
         Top             =   4750
         Width           =   1200
      End
      Begin VB.Label LblEmissao 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Index           =   1
         Left            =   2640
         TabIndex        =   39
         Top             =   4755
         Width           =   120
      End
      Begin VB.Label LblEmissao 
         AutoSize        =   -1  'True
         Caption         =   "Período   :"
         Height          =   210
         Index           =   0
         Left            =   150
         TabIndex        =   3
         Top             =   4755
         Width           =   720
      End
   End
End
Attribute VB_Name = "FrmRelEstBalancete"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    ListaRelatorio_Click
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    CarregaGrupo
    CarregaClasse
    CarregaEspecificacao
    CarregaSetor
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    TxtData = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    LblEmissao(2) = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Close #1
    End If
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo + "         " + ListaRelatorio.List(ListaRelatorio.ListIndex)
End Sub
 '****************************************************************************************************************************
Private Sub TxtData_GotFocus()
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If TxtData <> "" Then
         MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** GRUPO ************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaGrupo()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaGrupo.Clear
    ListaGrupoSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoGrupo " + Chr(13)
    SQL = SQL + " ORDER BY Nome,Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaGrupo.AddItem (Left(TblCons("Nome") + Space(30), 30) + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaGrupo_Click()
    LblDisp = ListaGrupo
End Sub
Private Sub ListaGrupo_DblClick()
    Lista = ListaGrupo
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaGrupoSelecionado.AddItem (Lista)
    '****************************************************************************************************************************
    ListaGrupo.RemoveItem (ListaGrupo.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaGrupo.SetFocus
End Sub
Private Sub ListaGrupoSelecionado_Click()
    LblDisp = ListaGrupoSelecionado
End Sub
Private Sub ListaGrupoSelecionado_DblClick()
    Lista = ListaGrupoSelecionado
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaGrupo.AddItem (Lista)
    '****************************************************************************************************************************
    ListaGrupoSelecionado.RemoveItem (ListaGrupoSelecionado.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaGrupoSelecionado.SetFocus
End Sub
Private Sub CmdGrupoTodos_Click()
    For A = 0 To ListaGrupo.ListCount - 1
        ListaGrupoSelecionado.AddItem (ListaGrupo.List(A))
    Next A
    ListaGrupo.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaGrupoSelecionado.SetFocus
End Sub
Private Sub CmdGrupoNenhum_Click()
    For A = 0 To ListaGrupoSelecionado.ListCount - 1
        ListaGrupo.AddItem (ListaGrupoSelecionado.List(A))
    Next A
    ListaGrupoSelecionado.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaGrupo.SetFocus
End Sub
'*********************************************************************************************************************************
'************************************************** CLASSE ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaClasse()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoClasse " + Chr(13)
    SQL = SQL + " ORDER BY Nome,Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaClasse.AddItem (Left(TblCons("Nome") + Space(30), 30) + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaClasse_Click()
    LblDisp = ListaClasse
End Sub
Private Sub ListaClasse_DblClick()
    Lista = ListaClasse
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaClasseSelecionado.AddItem (Lista)
    '****************************************************************************************************************************
    ListaClasse.RemoveItem (ListaClasse.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaClasse.SetFocus
End Sub
Private Sub ListaClasseSelecionado_Click()
    LblDisp = ListaClasseSelecionado
End Sub
Private Sub ListaClasseSelecionado_DblClick()
    Lista = ListaClasseSelecionado
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaClasse.AddItem (Lista)
    '****************************************************************************************************************************
    ListaClasseSelecionado.RemoveItem (ListaClasseSelecionado.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaClasseSelecionado.SetFocus
End Sub
Private Sub CmdClasseTodos_Click()
    For A = 0 To ListaClasse.ListCount - 1
        ListaClasseSelecionado.AddItem (ListaClasse.List(A))
    Next A
    ListaClasse.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaClasseSelecionado.SetFocus
End Sub
Private Sub CmdClasseNenhum_Click()
    For A = 0 To ListaClasseSelecionado.ListCount - 1
        ListaClasse.AddItem (ListaClasseSelecionado.List(A))
    Next A
    ListaClasseSelecionado.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaClasse.SetFocus
End Sub
'*********************************************************************************************************************************
'************************************************** ESPECIFICACAO ****************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEspecificacao()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEspecificacao.Clear
    ListaEspecificacaoSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoEspecificacao " + Chr(13)
    SQL = SQL + " ORDER BY Nome,Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEspecificacao.AddItem (Left(TblCons("Nome") + Space(30), 30) + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaEspecificacao_Click()
    LblDisp = ListaEspecificacao
End Sub
Private Sub ListaEspecificacao_DblClick()
    Lista = ListaEspecificacao
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaEspecificacaoSelecionado.AddItem (Lista)
    '****************************************************************************************************************************
    ListaEspecificacao.RemoveItem (ListaEspecificacao.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaEspecificacao.SetFocus
End Sub
Private Sub ListaEspecificacaoSelecionado_Click()
    LblDisp = ListaEspecificacaoSelecionado
End Sub
Private Sub ListaEspecificacaoSelecionado_DblClick()
    Lista = ListaEspecificacaoSelecionado
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaEspecificacao.AddItem (Lista)
    '****************************************************************************************************************************
    ListaEspecificacaoSelecionado.RemoveItem (ListaEspecificacaoSelecionado.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaEspecificacaoSelecionado.SetFocus
End Sub
Private Sub CmdEspecificacaoTodos_Click()
    For A = 0 To ListaEspecificacao.ListCount - 1
        ListaEspecificacaoSelecionado.AddItem (ListaEspecificacao.List(A))
    Next A
    ListaEspecificacao.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaEspecificacaoSelecionado.SetFocus
End Sub
Private Sub CmdEspecificacaoNenhum_Click()
    For A = 0 To ListaEspecificacaoSelecionado.ListCount - 1
        ListaEspecificacao.AddItem (ListaEspecificacaoSelecionado.List(A))
    Next A
    ListaEspecificacaoSelecionado.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaEspecificacao.SetFocus
End Sub
'*********************************************************************************************************************************
'************************************************** SETOR ************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaSetor()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaSetor.Clear
    ListaSetorSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoSetor " + Chr(13)
    SQL = SQL + " ORDER BY Nome,Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaSetor.AddItem (Left(TblCons("Nome") + Space(30), 30) + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaSetor_Click()
    LblDisp = ListaSetor
End Sub
Private Sub ListaSetor_DblClick()
    Lista = ListaSetor
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaSetorSelecionado.AddItem (Lista)
    '****************************************************************************************************************************
    ListaSetor.RemoveItem (ListaSetor.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaSetor.SetFocus
End Sub
Private Sub ListaSetorSelecionado_Click()
    LblDisp = ListaSetorSelecionado
End Sub
Private Sub ListaSetorSelecionado_DblClick()
    Lista = ListaSetorSelecionado
    If Lista = "" Then Exit Sub
    '****************************************************************************************************************************
    ListaSetor.AddItem (Lista)
    '****************************************************************************************************************************
    ListaSetorSelecionado.RemoveItem (ListaSetorSelecionado.ListIndex)
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaSetorSelecionado.SetFocus
End Sub
Private Sub CmdSetorTodos_Click()
    For A = 0 To ListaSetor.ListCount - 1
        ListaSetorSelecionado.AddItem (ListaSetor.List(A))
    Next A
    ListaSetor.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaSetorSelecionado.SetFocus
End Sub
Private Sub CmdSetorNenhum_Click()
    For A = 0 To ListaSetorSelecionado.ListCount - 1
        ListaSetor.AddItem (ListaSetorSelecionado.List(A))
    Next A
    ListaSetorSelecionado.Clear
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    ListaSetor.SetFocus
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    If ListaGrupoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Grupo ...", vbInformation, "Atenção !!!"
        ListaGrupo.SetFocus
        Exit Sub
    End If
    If ListaClasseSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Classe ...", vbInformation, "Atenção !!!"
        ListaClasse.SetFocus
        Exit Sub
    End If
    If ListaEspecificacaoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Especificacao ...", vbInformation, "Atenção !!!"
        ListaEspecificacao.SetFocus
        Exit Sub
    End If
    If ListaSetorSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Setor ...", vbInformation, "Atenção !!!"
        ListaSetor.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Screen.MousePointer = vbHourglass
    SQL = "SELECT COUNT(*) FROM CadProduto "
    Ok = False
    If ListaGrupo.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " Grupo IN("
        For A = 0 To ListaGrupoSelecionado.ListCount - 1
            SQL = SQL + AspTip + Right(ListaGrupoSelecionado.List(A), 5) + AspTip
            If A <> ListaGrupoSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        SQL = SQL + " ) " + Chr(13)
        Ok = True
    End If
    If ListaClasse.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " Classe IN("
        For A = 0 To ListaClasseSelecionado.ListCount - 1
            SQL = SQL + AspTip + Right(ListaClasseSelecionado.List(A), 5) + AspTip
            If A <> ListaClasseSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        SQL = SQL + " ) " + Chr(13)
    End If
    If ListaEspecificacao.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " Especificacao IN("
        For A = 0 To ListaEspecificacaoSelecionado.ListCount - 1
            SQL = SQL + AspTip + Right(ListaEspecificacaoSelecionado.List(A), 3) + AspTip
            If A <> ListaEspecificacaoSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        SQL = SQL + " ) " + Chr(13)
    End If
    If ListaSetor.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " Setor IN("
        For A = 0 To ListaSetorSelecionado.ListCount - 1
            SQL = SQL + AspTip + Right(ListaSetorSelecionado.List(A), 2) + AspTip
            If A <> ListaSetorSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        SQL = SQL + " ) " + Chr(13)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Termometro.Max = TblCons(0)
    Set TblCons = Nothing
    If Termometro.Max = 0 Then
        Me.Caption = Titulo
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
        Termometro.Visible = False
        '****************************************************************************************************************************
        MsgBox "Não existem Linhas para esta Seleção ...", vbInformation, "Atenção !!!"
        ListaGrupo.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadProdutoEstoqueRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Filtro = ""
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CadProdutoEstoqueRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Codigo                  VARCHAR2(7)  ," + Chr(13)
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    
    SQL = SQL + " QuantidadeIni           NUMBER(12,3) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioIni           NUMBER(16,4) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioIniTotal      NUMBER(16,4) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    
    SQL = SQL + " QuantidadeEnt           NUMBER(12,3) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioEnt           NUMBER(16,4) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioEntTotal      NUMBER(16,4) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    
    
    SQL = SQL + " QuantidadeSai           NUMBER(12,3) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioSai           NUMBER(16,4) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioSaiTotal      NUMBER(16,4) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    
    
    SQL = SQL + " QuantidadeDif           NUMBER(12,3) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioDif           NUMBER(16,4) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioDifTotal      NUMBER(16,4) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    
    SQL = SQL + " QuantidadeFim           NUMBER(12,3) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioFim           NUMBER(16,4) DEFAULT " + MSqlStr("0") + "," + Chr(13)
    SQL = SQL + " CustoMedioFimTotal      NUMBER(16,4) DEFAULT " + MSqlStr("0") + ")" + Chr(13)
    
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " CREATE INDEX IX_CadProdutoEstoqueRel ON " + UsuarioOracle + ".CadProdutoEstoqueRel (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " INSERT INTO " + UsuarioOracle + ".CadProdutoEstoqueRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " Codigo ," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0 " + Chr(13)
    
    SQL = SQL + " FROM CadProduto" + Chr(13)
    Ok = False
    If ListaGrupo.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        Filtro = Filtro + " Grupo ("
        SQL = SQL + " Grupo IN("
        For A = 0 To ListaGrupoSelecionado.ListCount - 1
            Filtro = Filtro + Right(ListaGrupoSelecionado.List(A), 5) + " "
            SQL = SQL + AspTip + Right(ListaGrupoSelecionado.List(A), 5) + AspTip
            If A <> ListaGrupoSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        Filtro = Filtro + ")"
        SQL = SQL + " ) " + Chr(13)
        Ok = True
    End If
    If ListaClasse.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        Filtro = Filtro + " Classe ("
        SQL = SQL + " Classe IN("
        For A = 0 To ListaClasseSelecionado.ListCount - 1
            Filtro = Filtro + Right(ListaClasseSelecionado.List(A), 5) + " "
            SQL = SQL + AspTip + Right(ListaClasseSelecionado.List(A), 5) + AspTip
            If A <> ListaClasseSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        Filtro = Filtro + ")"
        SQL = SQL + " ) " + Chr(13)
    End If
    If ListaEspecificacao.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        Filtro = Filtro + " Especificacao ("
        SQL = SQL + " Especificacao IN("
        For A = 0 To ListaEspecificacaoSelecionado.ListCount - 1
            Filtro = Filtro + Right(ListaEspecificacaoSelecionado.List(A), 3) + " "
            SQL = SQL + AspTip + Right(ListaEspecificacaoSelecionado.List(A), 3) + AspTip
            If A <> ListaEspecificacaoSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        Filtro = Filtro + ")"
        SQL = SQL + " ) " + Chr(13)
    End If
    If ListaSetor.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        Filtro = Filtro + " Setor ("
        SQL = SQL + " Setor IN("
        For A = 0 To ListaSetorSelecionado.ListCount - 1
            Filtro = Filtro + Right(ListaSetorSelecionado.List(A), 2) + " "
            SQL = SQL + AspTip + Right(ListaSetorSelecionado.List(A), 2) + AspTip
            If A <> ListaSetorSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        Filtro = Filtro + ")"
        SQL = SQL + " ) " + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    Set TblCons = Nothing
    '************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " DataBase      DATE        ," + Chr(13)
    SQL = SQL + " Observacao    VARCHAR2(30)," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Observacao,Filtro)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TxtData) + "," + Chr(13)
    If OptQtd(0).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(0).Caption) + AspTip + "," + Chr(13)
    If OptQtd(1).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(1).Caption) + AspTip + "," + Chr(13)
    If OptQtd(2).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(2).Caption) + AspTip + "," + Chr(13)
    If OptQtd(3).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(3).Caption) + AspTip + "," + Chr(13)
    If OptQtd(4).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(4).Caption) + AspTip + "," + Chr(13)
    If OptQtd(5).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(5).Caption) + AspTip + "," + Chr(13)
    SQL = SQL + " " + AspTip + Left(Replace(Filtro, " )", ")"), 2048) + AspTip + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '************************************************************************************************************************
    SQL = "SELECT Codigo,Nome FROM CadProduto "
    Ok = False
    If ListaGrupo.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " Grupo IN("
        For A = 0 To ListaGrupoSelecionado.ListCount - 1
            SQL = SQL + AspTip + Right(ListaGrupoSelecionado.List(A), 5) + AspTip
            If A <> ListaGrupoSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        SQL = SQL + " ) " + Chr(13)
        Ok = True
    End If
    If ListaClasse.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " Classe IN("
        For A = 0 To ListaClasseSelecionado.ListCount - 1
            SQL = SQL + AspTip + Right(ListaClasseSelecionado.List(A), 5) + AspTip
            If A <> ListaClasseSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        SQL = SQL + " ) " + Chr(13)
    End If
    If ListaEspecificacao.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " Especificacao IN("
        For A = 0 To ListaEspecificacaoSelecionado.ListCount - 1
            SQL = SQL + AspTip + Right(ListaEspecificacaoSelecionado.List(A), 3) + AspTip
            If A <> ListaEspecificacaoSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        SQL = SQL + " ) " + Chr(13)
    End If
    If ListaSetor.ListCount <> 0 Then
        If Ok = False Then
            SQL = SQL + " WHERE " + Chr(13)
        Else
            SQL = SQL + " AND " + Chr(13)
        End If
        SQL = SQL + " Setor IN("
        For A = 0 To ListaSetorSelecionado.ListCount - 1
            SQL = SQL + AspTip + Right(ListaSetorSelecionado.List(A), 2) + AspTip
            If A <> ListaSetorSelecionado.ListCount - 1 Then SQL = SQL + ","
        Next A
        SQL = SQL + " ) " + Chr(13)
    End If
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Termometro.Value = Termometro.Value + 1
            Produto = TblCons("Codigo")
            Nome = TblCons("Nome")
            '********************************************************************************************************************
            Lj = TblWorkEmp("Empresa")
            '************************************************************************************************************************
            Me.Caption = "Carregando Produto : " + Produto + "   " + Nome + "  [ Saldo Inicial ]"
            '********************************************************************************************************************
            EstoqueEmpresa = Lj
            EstoqueProduto = Produto
            If EstoqueProduto = "07917-0" Then
            ll = ll
            End If
            '************************************************************************************************************************
            Call VerEstoque("EstMovimento", EstoqueEmpresa, EstoqueProduto, TxtData, "Inicial")
             '************************************************************************************************************************
            QuantidadeIni = EstoqueIniQtd
            CustoMedioIni = EstoqueIniUni
            CustoMedioIniTotal = EstoqueIniVlr
            
            Call VerEstoque("EstMovimento", EstoqueEmpresa, EstoqueProduto, TxtData, "Inicial")
            '************************************************************************************************************************
            Me.Caption = "Carregando Produto : " + Produto + "   " + Nome + "  [    Entradas   ]"
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " SUM(Quantidade) AS QuantidadeEnt," + Chr(13)
            SQL = SQL + " SUM(CustoTotal) AS CustoMedioEntTotal" + Chr(13)
            SQL = SQL + " FROM" + Chr(13)
            SQL = SQL + " EstMovimento" + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " Empresa = " + AspTip + Lj + AspTip + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " Produto = " + MSqlStr(Produto) + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " Data BETWEEN " + MSqlDat(TxtData) + " AND " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
            SQL = SQL + " AND"
            SQL = SQL + " Tipo IN (" + Chr(13)
            SQL = SQL + " " + AspTip + UCase("COMPRAS") + AspTip + "," + Chr(13)
            SQL = SQL + " " + AspTip + UCase("ENTR.DVS") + AspTip + "," + Chr(13)
            SQL = SQL + " " + AspTip + UCase("TR.ENTRADA") + AspTip + ")" + Chr(13)
            Set TblConsMov = AbreTabela.SqlSELECT(SQL)
            QuantidadeEnt = MVal(TblConsMov("QuantidadeEnt"))
            CustoMedioEntTotal = MVal(TblConsMov("CustoMedioEntTotal"))
            If QuantidadeEnt <> 0 Then
                CustoMedioEnt = CustoMedioEntTotal / QuantidadeEnt
            Else
                CustoMedioEnt = 0
            End If
            Set TblConsMov = Nothing
            '****************************************************************************************************************************
            Me.Caption = "Carregando Produto : " + Produto + "   " + Nome + "  [     Saídas    ]"
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " SUM(Quantidade) AS QuantidadeSai," + Chr(13)
            SQL = SQL + " SUM(CustoTotal) AS CustoMedioSaiTotal" + Chr(13)
            SQL = SQL + " FROM" + Chr(13)
            SQL = SQL + " EstMovimento" + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " Empresa = " + AspTip + Lj + AspTip + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " Produto = " + MSqlStr(Produto) + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " Data BETWEEN " + MSqlDat(TxtData) + " AND " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
            SQL = SQL + " AND"
            SQL = SQL + " Tipo IN (" + Chr(13)
            SQL = SQL + " " + AspTip + UCase("SAIDA.DVS") + AspTip + "," + Chr(13)
            SQL = SQL + " " + AspTip + UCase("SAIDA.FAT") + AspTip + "," + Chr(13)
            SQL = SQL + " " + AspTip + UCase("TR.SAIDA") + AspTip + ")" + Chr(13)
            Set TblConsMov = AbreTabela.SqlSELECT(SQL)
            QuantidadeSai = MVal(TblConsMov("QuantidadeSai"))
            CustoMedioSaiTotal = MVal(TblConsMov("CustoMedioSaiTotal"))
            If QuantidadeSai <> 0 Then
                CustoMedioSai = CustoMedioSaiTotal / QuantidadeSai
            Else
                CustoMedioSai = 0
            End If
            Set TblConsMov = Nothing
            '****************************************************************************************************************************
            Me.Caption = "Carregando Produto : " + Produto + "   " + Nome + "  [  Saldo Final  ]"
            '********************************************************************************************************************
            EstoqueEmpresa = Lj
            EstoqueProduto = Produto
            '************************************************************************************************************************
            Call VerEstoque("EstMovimento", EstoqueEmpresa, EstoqueProduto, Format(TblWorkEmp("Data"), "DD/MM/YYYY"), "Final")
            '************************************************************************************************************************
            QuantidadeFim = EstoqueFimQtd
            CustoMedioFim = EstoqueFimUni
            CustoMedioFimTotal = EstoqueFimVlr
            '************************************************************************************************************************
            QuantidadeDif = EstoqueIniQtd + QuantidadeEnt - EstoqueFimQtd
            CustoMedioDifTotal = EstoqueIniQtdTotal + QuantidadeEntTotal - EstoqueFimQtdTotal
            If QuantidadeDif <> 0 Then
                CustoMedioDif = CustoMedioDifTotal / QuantidadeDif
            Else
                CustoMedioDif = 0
            End If
            '************************************************************************************************************************
            SQL = "UPDATE " + UsuarioOracle + ".CadProdutoEstoqueRel SET " + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + " QuantidadeIni = " + AspTip + MStr(QuantidadeIni) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioIni = " + AspTip + MStr(CustoMedioIni) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioIniTotal = " + AspTip + MStr(CustoMedioIniTotal) + AspTip + "," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + " QuantidadeEnt = " + AspTip + MStr(QuantidadeEnt) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioEnt = " + AspTip + MStr(CustoMedioEnt) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioEntTotal = " + AspTip + MStr(CustoMedioEntTotal) + AspTip + "," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + " QuantidadeSai = " + AspTip + MStr(QuantidadeSai) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioSai = " + AspTip + MStr(CustoMedioSai) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioSaiTotal = " + AspTip + MStr(CustoMedioSaiTotal) + AspTip + "," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + " QuantidadeDif = " + AspTip + MStr(QuantidadeDif) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioDif = " + AspTip + MStr(CustoMedioDif) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioDifTotal = " + AspTip + MStr(CustoMedioDifTotal) + AspTip + "," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + " QuantidadeFim = " + MSqlNum(EstoqueFimQtd) + "," + Chr(13)
            SQL = SQL + " CustoMedioFim = " + AspTip + MStr(EstoqueFimUni) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioFimTotal = " + AspTip + MStr(EstoqueFimVlr) + AspTip + " " + Chr(13)
            SQL = SQL + " WHERE  "
            SQL = SQL + " Codigo = " + MSqlStr(Produto)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldos ..."
    '****************************************************************************************************************************
    If OptQtd(0).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoEstoqueRel WHERE QuantidadeFim <= " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptQtd(1).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoEstoqueRel WHERE QuantidadeFim <> " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptQtd(2).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoEstoqueRel WHERE QuantidadeFim >= " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptQtd(3).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoEstoqueRel WHERE QuantidadeFim >  " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptQtd(4).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoEstoqueRel WHERE QuantidadeFim <  " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption + Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
 Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
  


