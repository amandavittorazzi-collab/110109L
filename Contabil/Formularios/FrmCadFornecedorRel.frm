VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCadFornecedorRel 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios do Cadastro de Fornecedores"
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
   Icon            =   "FrmCadFornecedorRel.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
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
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   120
         Picture         =   "FrmCadFornecedorRel.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   90
         Picture         =   "FrmCadFornecedorRel.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2760
         Picture         =   "FrmCadFornecedorRel.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   5870
         Width           =   1800
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2190
         Top             =   5910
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
         Height          =   3750
         Left            =   100
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   6615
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
            Height          =   3195
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4590
         TabIndex        =   3
         Top             =   180
         Width           =   6825
         _Version        =   65536
         _ExtentX        =   12039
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
         Begin VB.ListBox ListaFornecedor 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2760
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   35
            Top             =   2820
            Width           =   3000
         End
         Begin VB.ListBox ListaFornecedorSelecionado 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2760
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   34
            Top             =   2820
            Width           =   3000
         End
         Begin VB.PictureBox CmdFornecedorOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCadFornecedorRel.frx":0EA8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   33
            ToolTipText     =   "Filtrar"
            Top             =   4200
            Width           =   300
         End
         Begin VB.PictureBox CmdFornecedorNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCadFornecedorRel.frx":1072
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   32
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   3900
            Width           =   300
         End
         Begin VB.PictureBox CmdFornecedorTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCadFornecedorRel.frx":123C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   31
            ToolTipText     =   "Selecionar Todos"
            Top             =   3600
            Width           =   300
         End
         Begin VB.ListBox ListaTipoSelecionado 
            BackColor       =   &H00E3FDFB&
            Height          =   900
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   10
            Top             =   350
            Width           =   3000
         End
         Begin VB.ListBox ListaTipo 
            BackColor       =   &H00E3FDFB&
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   5
            Top             =   350
            Width           =   3000
         End
         Begin VB.PictureBox CmdTipoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCadFornecedorRel.frx":1406
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   8
            ToolTipText     =   "Filtrar"
            Top             =   960
            Width           =   300
         End
         Begin VB.PictureBox CmdTipoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCadFornecedorRel.frx":15D0
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   7
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   660
            Width           =   300
         End
         Begin VB.PictureBox CmdTipoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCadFornecedorRel.frx":179A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   6
            ToolTipText     =   "Selecionar Todos"
            Top             =   360
            Width           =   300
         End
         Begin VB.PictureBox CmdUFTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3270
            Picture         =   "FrmCadFornecedorRel.frx":1964
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   13
            ToolTipText     =   "Selecionar Todos"
            Top             =   1530
            Width           =   300
         End
         Begin VB.PictureBox CmdUFNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3270
            Picture         =   "FrmCadFornecedorRel.frx":1B2E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   14
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   1830
            Width           =   300
         End
         Begin VB.PictureBox CmdUFOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3270
            Picture         =   "FrmCadFornecedorRel.frx":1CF8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   15
            ToolTipText     =   "Filtrar"
            Top             =   2130
            Width           =   300
         End
         Begin VB.ListBox ListaUFSelecionado 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   1480
            Width           =   3000
         End
         Begin VB.ListBox ListaUF 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   1480
            Width           =   3000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "FORNECEDOR"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   105
            TabIndex        =   37
            Top             =   2610
            Width           =   3000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3675
            TabIndex        =   36
            Top             =   2610
            Width           =   3000
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3680
            TabIndex        =   9
            Top             =   120
            Width           =   3000
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "TIPO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   4
            Top             =   120
            Width           =   3000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3680
            TabIndex        =   16
            Top             =   1280
            Width           =   3000
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "UFs"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   11
            Top             =   1280
            Width           =   3000
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00E3FDFB&
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   100
            TabIndex        =   18
            Top             =   5760
            Width           =   6615
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   525
         Left            =   100
         TabIndex        =   21
         Top             =   4590
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   926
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
         Begin VB.TextBox TxtEmiFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   23
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   22
            Top             =   150
            Width           =   1400
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   25
            Top             =   150
            Width           =   120
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Cadastro :"
            Height          =   210
            Left            =   105
            TabIndex        =   24
            Top             =   150
            Width           =   750
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   465
         Left            =   100
         TabIndex        =   26
         Top             =   4020
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7761
         _ExtentY        =   820
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin Threed.SSOption OptAtivo 
            Height          =   225
            Left            =   120
            TabIndex        =   27
            Top             =   180
            Width           =   1400
            _Version        =   65536
            _ExtentX        =   2469
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Ativo"
            ForeColor       =   192
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
         Begin Threed.SSOption OptInativo 
            Height          =   225
            Left            =   1560
            TabIndex        =   28
            Top             =   180
            Width           =   1400
            _Version        =   65536
            _ExtentX        =   2469
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Inativo"
            ForeColor       =   32768
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
         Begin Threed.SSOption OptGeral 
            Height          =   225
            Left            =   3390
            TabIndex        =   29
            Top             =   180
            Width           =   705
            _Version        =   65536
            _ExtentX        =   1235
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Geral"
            ForeColor       =   8388608
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
            Font3D          =   1
         End
      End
   End
End
Attribute VB_Name = "FrmCadFornecedorRel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'*********************************************************************************************************************************
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
'*********************************************************************************************************************************
Dim MesAnoBase
'*********************************************************************************************************************************
Dim Titulo As String
Dim CamRel As String

Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CamRel = CaminhoRelatorio
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    Me.Show
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    SQL = " SELECT MIN(Cadastro) AS Cadastro " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadFornecedor " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEmiIni = Format(TblCons("Cadastro"), "DD/MM/YYYY")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    'TxtEmiIni = "01/01/" + Right(Format(TblWorkEmp("Data"), "DD/MM/YYYY"), 4)
    TxtEmiFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtEmiIni.SetFocus
    Screen.MousePointer = 0
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CamRel + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("Notepad.Exe " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CamRel + Mid(Me.Name, 4) + ".Txt"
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
            If (ArquivExiste(CamRel + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
'*********************************************************************************************************************************
'************************************************** FILTRAR **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    CarregaTipo
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** TIPO *************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaTipo()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaTipo.Clear
    ListaTipoSelecionado.Clear
    ListaUF.Clear
    ListaUFSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    LimpaLista ("Tipo")
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadFornecedorTipo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Tipo FROM CadFornecedor " + Chr(13)
    SQL = SQL + "             WHERE " + Chr(13)
    SQL = SQL + "             Cadastro BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    If OptAtivo.Value = True Then
        SQL = SQL + "               AND " + Chr(13)
        SQL = SQL + "               Ativo IS NOT NULL" + Chr(13)
    End If
    If OptInativo.Value = True Then
        SQL = SQL + "               AND " + Chr(13)
        SQL = SQL + "               Ativo IS  NULL" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Tipo)"
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaTipo.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub

Private Sub ListaTipo_DblClick()
    Lista = ListaTipo
    If Lista = "" Then Exit Sub
    ListaTipo.RemoveItem (ListaTipo.ListIndex)
    ListaTipoSelecionado.AddItem (Lista)
    ListaTipo.SetFocus
    '****************************************************************************************************************************
    ListaUF.Clear
    ListaUFSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaTipoSelecionado_DblClick()
    Lista = ListaTipoSelecionado
    If Lista = "" Then Exit Sub
    ListaTipo.AddItem (Lista)
    ListaTipoSelecionado.RemoveItem (ListaTipoSelecionado.ListIndex)
    ListaTipoSelecionado.SetFocus
    '****************************************************************************************************************************
    ListaUF.Clear
    ListaUFSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaTipo_Click()
    LblDisp = ListaTipo
    '****************************************************************************************************************************
    LimpaLista ("Tipo")
    '****************************************************************************************************************************
End Sub
Private Sub ListaTipoSelecionado_Click()
    LblDisp = ListaTipoSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Tipo")
    '****************************************************************************************************************************
End Sub
Private Sub CmdTipoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaTipo.ListCount - 1
        ListaTipoSelecionado.AddItem (ListaTipo.List(A))
    Next A
    ListaTipo.Clear
    ListaTipoSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Tipo")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdTipoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaTipoSelecionado.ListCount - 1
        ListaTipo.AddItem (ListaTipoSelecionado.List(A))
    Next A
    ListaTipoSelecionado.Clear
    ListaTipo.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Tipo")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdTipoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaTipoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Tipo ...", vbExclamation, "Atenção !!!"
        ListaTipo.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroTipoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroTipoTmp" + Chr(13)
    SQL = SQL + " (Tipo   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '****************************************************************************************************************************
    Call SqlLdrCtl(UsuarioOracle, "FiltroTipoTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaTipoSelecionado.ListCount - 1
        Print #SqlLdrBuf, Left(ListaTipoSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Tipo ON " + UsuarioOracle + ".FiltroTipoTmp (Tipo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaUF
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** UF ***************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaUF()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaUF.Clear
    ListaUFSelecionado.Clear
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    LimpaLista ("UF")
    '****************************************************************************************************************************
    SQL = " SELECT Cep.UF " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadFornecedor,Cep" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadFornecedor.Cadastro BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadFornecedor.Tipo IN(SELECT Tipo FROM " + UsuarioOracle + ".FiltroTipoTmp)"
    If OptAtivo.Value = True Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Ativo IS NOT NULL" + Chr(13)
    End If
    If OptInativo.Value = True Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Ativo IS NULL" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Cep.UF "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaUF.AddItem (TblCons("UF"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaUF_DblClick()
    Lista = ListaUF
    If Lista = "" Then Exit Sub
    ListaUF.RemoveItem (ListaUF.ListIndex)
    ListaUFSelecionado.AddItem (Lista)
    ListaUF.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaUFSelecionado_DblClick()
    Lista = ListaUFSelecionado
    If Lista = "" Then Exit Sub
    ListaUF.AddItem (Lista)
    ListaUFSelecionado.RemoveItem (ListaUFSelecionado.ListIndex)
    ListaUFSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaUF_Click()
    LblDisp = ListaUF
    '****************************************************************************************************************************
    LimpaLista ("UF")
    '****************************************************************************************************************************
End Sub
Private Sub ListaUFSelecionado_Click()
    LblDisp = ListaUFSelecionado
    '****************************************************************************************************************************
    LimpaLista ("UF")
    '****************************************************************************************************************************
End Sub
Private Sub CmdUFTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaUF.ListCount - 1
        ListaUFSelecionado.AddItem (ListaUF.List(A))
    Next A
    ListaUF.Clear
    ListaUFSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("UF")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdUFNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaUFSelecionado.ListCount - 1
        ListaUF.AddItem (ListaUFSelecionado.List(A))
    Next A
    ListaUFSelecionado.Clear
    ListaUF.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("UF")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdUFOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaUFSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Tabela ...", vbExclamation, "Atenção !!!"
        ListaUF.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroUFTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroUFTmp" + Chr(13)
    SQL = SQL + " (Tabela   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroUFTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaUFSelecionado.ListCount - 1
        Print #SqlLdrBuf, Left(ListaUFSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Tabela ON " + UsuarioOracle + ".FiltroUFTmp (Tabela) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaFornecedor
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Fornecedor *******************************************************************
'*********************************************************************************************************************************
Private Sub CarregaFornecedor()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista ("Fornecedor")
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT CadFornecedor.Razao,CadFornecedor.Codigo " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadFornecedor,Cep" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadFornecedor.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadFornecedor.Cadastro BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadFornecedor.Tipo IN(SELECT Tipo FROM " + UsuarioOracle + ".FiltroTipoTmp)"
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Cep.Uf IN(SELECT Uf FROM " + UsuarioOracle + ".FiltroUfTmp)"
    If OptAtivo.Value = True Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Ativo IS NOT NULL" + Chr(13)
    End If
    If OptInativo.Value = True Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Ativo IS NULL" + Chr(13)
    End If
    SQL = SQL + " ORDER BY CadFornecedor.Razao,CadFornecedor.Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaFornecedor.AddItem (Left(TblCons("Razao") + Space(80), 80) + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaFornecedor_DblClick()
    Lista = ListaFornecedor
    If Lista = "" Then Exit Sub
    ListaFornecedor.RemoveItem (ListaFornecedor.ListIndex)
    ListaFornecedorSelecionado.AddItem (Lista)
    ListaFornecedor.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Fornecedor")
    '****************************************************************************************************************************
End Sub
Private Sub ListaFornecedorSelecionado_DblClick()
    Lista = ListaFornecedorSelecionado
    If Lista = "" Then Exit Sub
    ListaFornecedor.AddItem (Lista)
    ListaFornecedorSelecionado.RemoveItem (ListaFornecedorSelecionado.ListIndex)
    ListaFornecedorSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Fornecedor")
    '****************************************************************************************************************************
End Sub
Private Sub ListaFornecedor_Click()
    LblDisp = ListaFornecedor
    '****************************************************************************************************************************
    LimpaLista ("Fornecedor")
    '****************************************************************************************************************************
End Sub
Private Sub ListaFornecedorSelecionado_Click()
    LblDisp = ListaFornecedorSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Fornecedor")
    '****************************************************************************************************************************
End Sub
Private Sub CmdFornecedorTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaFornecedor.ListCount - 1
        ListaFornecedorSelecionado.AddItem (ListaFornecedor.List(A))
    Next A
    ListaFornecedor.Clear
    ListaFornecedorSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Fornecedor")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdFornecedorNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaFornecedorSelecionado.ListCount - 1
        ListaFornecedor.AddItem (ListaFornecedorSelecionado.List(A))
    Next A
    ListaFornecedorSelecionado.Clear
    ListaFornecedor.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Fornecedor")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdFornecedorOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaFornecedorSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Fornecedor ...", vbExclamation, "Atenção !!!"
        ListaFornecedor.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroFornecedorTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroFornecedorTmp" + Chr(13)
    SQL = SQL + " (Fornecedor   VARCHAR2(7))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroFornecedorTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaFornecedorSelecionado.ListCount - 1
        Print #SqlLdrBuf, Right(ListaFornecedorSelecionado.List(A), 7)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Fornecedor ON " + UsuarioOracle + ".FiltroFornecedorTmp (Fornecedor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaRelatorio
    CmdImpOK.Enabled = True
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** RELATORIO ********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaRelatorio()
    '****************************************************************************************************************************
    Titulo = Me.Caption
    Me.Caption = "Limpando a Tabela ..."
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadFornecedorRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To 99
        '************************************************************************************************************************
        SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO)"
        SQL = SQL + " VALUES ("
        SQL = SQL + AspTip + Right("00" + CStr(A), 2) + AspTip + ","
        SQL = SQL + AspTip + " CADASTRO : " + TxtEmiIni + " A " + TxtEmiFin + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '****************************************************************************************************************************
    Me.Caption = "Carregando Registros ..."
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CadFornecedorRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM " + Chr(13)
    SQL = SQL + " CadFornecedor " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Fornecedor FROM " + UsuarioOracle + ".FiltroFornecedorTmp" + ")" + Chr(13)
    If OptAtivo.Value = True Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Ativo IS NOT NULL" + Chr(13)
    End If
    If OptInativo.Value = True Then
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Ativo IS  NULL" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Codigo ON " + UsuarioOracle + ".CadFornecedorRel (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CamRel + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
Private Sub OptAtivo_Click(Value As Integer)
    LimpaLista ("Geral")
End Sub
Private Sub OptInativo_Click(Value As Integer)
    LimpaLista ("Geral")
End Sub
Private Sub OptGeral_Click(Value As Integer)
    LimpaLista ("Geral")
End Sub
Function LimpaLista(ByVal Lista As String)
If UCase(Lista) = UCase("Fornecedor") Then Exit Function
ListaFornecedor.Clear
ListaFornecedorSelecionado.Clear
If UCase(Lista) = UCase("Uf") Then Exit Function
ListaUF.Clear
ListaUFSelecionado.Clear
If UCase(Lista) = UCase("Tipo") Then Exit Function
ListaTipo.Clear
ListaTipoSelecionado.Clear
End Function
Private Sub TxtEmiIni_GotFocus()
    TxtEmiIni.SelStart = 0
    TxtEmiIni.SelLength = Len(TxtEmiIni)
End Sub
Private Sub TxtEmiIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiIni_LostFocus()
     TxtEmiIni = PFormat(TxtEmiIni, "##/##/####")
End Sub
Private Sub TxtEmiFin_GotFocus()
    TxtEmiFin.SelStart = 0
    TxtEmiFin.SelLength = Len(TxtEmiFin)
End Sub
Private Sub TxtEmiFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiFin_LostFocus()
    TxtEmiFin = PFormat(TxtEmiFin, "##/##/####")
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
