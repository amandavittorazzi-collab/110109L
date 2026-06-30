VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmCafRelMapa 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios do Mapa Correção Monetária"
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
   Icon            =   "FrmCafRelMapa.frx":0000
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
         Picture         =   "FrmCafRelMapa.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   90
         Picture         =   "FrmCafRelMapa.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2760
         Picture         =   "FrmCafRelMapa.frx":0B9E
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
         WindowShowGroupTree=   -1  'True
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
         Left            =   4650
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
         Begin VB.ListBox ListaEmpresaSelecionado 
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
            Height          =   1530
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   10
            Top             =   400
            Width           =   3000
         End
         Begin VB.ListBox ListaEmpresa 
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
            Height          =   1530
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   5
            Top             =   400
            Width           =   3000
         End
         Begin VB.PictureBox CmdEmpresaOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmCafRelMapa.frx":0EA8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   8
            ToolTipText     =   "Filtrar"
            Top             =   1260
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmCafRelMapa.frx":1072
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   7
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   960
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmCafRelMapa.frx":123C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   6
            ToolTipText     =   "Selecionar Todos"
            Top             =   660
            Width           =   300
         End
         Begin VB.PictureBox CmdClasseTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmCafRelMapa.frx":1406
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   13
            ToolTipText     =   "Selecionar Todos"
            Top             =   3480
            Width           =   300
         End
         Begin VB.PictureBox CmdClasseNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmCafRelMapa.frx":15D0
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   14
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   3780
            Width           =   300
         End
         Begin VB.PictureBox CmdClasseOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmCafRelMapa.frx":179A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   15
            ToolTipText     =   "Filtrar"
            Top             =   4080
            Width           =   300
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
            Height          =   3210
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   2280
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
            Height          =   3210
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   2280
            Width           =   3000
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   9
            Top             =   165
            Width           =   3000
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESA"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   4
            Top             =   165
            Width           =   3000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3705
            TabIndex        =   16
            Top             =   2085
            Width           =   3000
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "CLASSE"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   105
            TabIndex        =   11
            Top             =   2085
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
            Height          =   195
            Left            =   2700
            TabIndex        =   25
            Top             =   150
            Width           =   105
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Data Base :"
            Height          =   195
            Left            =   105
            TabIndex        =   24
            Top             =   150
            Width           =   840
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
         Begin Threed.SSOption OptAberto 
            Height          =   225
            Left            =   120
            TabIndex        =   27
            Top             =   180
            Width           =   1400
            _Version        =   65536
            _ExtentX        =   2469
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Aberto"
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
         Begin Threed.SSOption OptBaixado 
            Height          =   225
            Left            =   1560
            TabIndex        =   28
            Top             =   180
            Width           =   1400
            _Version        =   65536
            _ExtentX        =   2469
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Baixado"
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
Attribute VB_Name = "FrmCafRelMapa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
'****************************************************************************************************************************
Dim MesAnoBase
'****************************************************************************************************************************
Dim Titulo As String
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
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
    If EmpresaFixa <> 0 Then
        ListaEmpresa.Enabled = False
        ListaEmpresaSelecionado.Enabled = False
        CmdEmpresaTodos.Enabled = False
        CmdEmpresaNenhum.Enabled = False
    End If
   '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    TxtEmiIni = "01/01/" + Right(Format(TblWorkEmp("Data"), "DD/MM/YYYY"), 4)
    TxtEmiFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    CalcMesAno
    '****************************************************************************************************************************
    TxtEmiIni.SetFocus
    Screen.MousePointer = 0
End Sub

Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim Rel(99)                                                                As String
    Dim RemMax                                                                 As Integer
    '****************************************************************************************************************************
    RemMax = 0
    '****************************************************************************************************************************
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Correçao Monetaria Anual - Modelo 3     ", 40) + "CafBensCorrMonAnual.Rpt"
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    If ArquivExiste(Arq) Then Kill Arq
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Open Arq For Output As #1
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    Print #1, Tit
    '****************************************************************************************************************************
    For ALoop = 1 To RemMax - 1
        For BLoop = ALoop + 1 To RemMax
            If Rel(ALoop) > Rel(BLoop) Then
                SWAP Rel(ALoop), Rel(BLoop)
            End If
        Next BLoop
    Next ALoop
    '****************************************************************************************************************************
    For ALoop = 1 To RemMax
        Print #1, Rel(ALoop)
    Next ALoop
    Close #1
    '****************************************************************************************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Open Arq For Input As #1
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** FILTRAR **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If ListaRelatorio.ListIndex < 0 Then
       MsgBox "Selecione um Relatório ...", vbInformation, "Atenção ! ! !"
       ListaRelatorio.SetFocus
       Exit Sub
    End If
   '****************************************************************************************************************************
    CarregaEmpresa
   '****************************************************************************************************************************
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub

'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Fantasia " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Empresa FROM CafBens " + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               WHERE " + Chr(13)
       SQL = SQL + "               DataBaixa IS NULL)" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               WHERE " + Chr(13)
       SQL = SQL + "               DataBaixa IS NOT NULL)" + Chr(13)
    End If
    If OptGeral.Value = True Then
       SQL = SQL + ")" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Codigo,Fantasia"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + " " + Left(TblCons("Fantasia") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresa.RemoveItem (ListaEmpresa.ListIndex)
    ListaEmpresaSelecionado.AddItem (Lista)
    ListaEmpresa.SetFocus
    '****************************************************************************************************************************
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    ListaEmpresaSelecionado.RemoveItem (ListaEmpresaSelecionado.ListIndex)
    ListaEmpresaSelecionado.SetFocus
    '****************************************************************************************************************************
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresa_Click()
    LblDisp = ListaEmpresa
End Sub
Private Sub ListaEmpresaSelecionado_Click()
    LblDisp = ListaEmpresaSelecionado
End Sub
Private Sub CmdEmpresaTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
    '****************************************************************************************************************************
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpresaNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
    '****************************************************************************************************************************
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpresaOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Empresa ...", vbInformation, "Atenção ! ! !"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + Chr(13)
    SQL = SQL + " (Empresa   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp " + Chr(13)
        SQL = SQL + " SELECT " + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '******************************************************************************************************************
    SQL = " CREATE INDEX IX_Empresa ON " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaClasse
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Classe ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaClasse()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CafClasse" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Classe FROM CafBens " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NULL)" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND " + Chr(13)
       SQL = SQL + "               DataBaixa IS NOT NULL)" + Chr(13)
    End If
    If OptGeral.Value = True Then
       SQL = SQL + ")" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaClasse.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaClasse_DblClick()
    Lista = ListaClasse
    If Lista = "" Then Exit Sub
    ListaClasse.RemoveItem (ListaClasse.ListIndex)
    ListaClasseSelecionado.AddItem (Lista)
    ListaClasse.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaClasseSelecionado_DblClick()
    Lista = ListaClasseSelecionado
    If Lista = "" Then Exit Sub
    ListaClasse.AddItem (Lista)
    ListaClasseSelecionado.RemoveItem (ListaClasseSelecionado.ListIndex)
    ListaClasseSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaClasse_Click()
    LblDisp = ListaClasse
End Sub
Private Sub ListaClasseSelecionado_Click()
    LblDisp = ListaClasseSelecionado
End Sub
Private Sub CmdClasseTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaClasse.ListCount - 1
        ListaClasseSelecionado.AddItem (ListaClasse.List(A))
    Next A
    ListaClasse.Clear
    ListaClasseSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdClasseNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaClasseSelecionado.ListCount - 1
        ListaClasse.AddItem (ListaClasseSelecionado.List(A))
    Next A
    ListaClasseSelecionado.Clear
    ListaClasse.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdClasseOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaClasseSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Classe ...", vbInformation, "Atenção ! ! !"
        ListaClasse.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroClasseTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroClasseTmp" + Chr(13)
    SQL = SQL + " (Classe   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    For A = 0 To ListaClasseSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroClasseTmp " + Chr(13)
        SQL = SQL + " SELECT " + MSqlStr(Left(ListaClasseSelecionado.List(A), 2)) + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classe ON " + "T" + UsuarioCodigo + "_FiltroClasseTmp (Classe) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaRelatorio
    CmdImpOK.Enabled = True
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Relatorio ********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaRelatorio()
    '****************************************************************************************************************************
    Titulo = Me.Caption
    Me.Caption = "Limpando a Tabela ..."
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_CafBensRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_CafBensCalcRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To 99
        '************************************************************************************************************************
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs"
        SQL = SQL + " (EMPRESA,PERIODO)"
        SQL = SQL + " VALUES ("
        SQL = SQL + AspTip + Right("00" + CStr(A), 2) + AspTip + ","
        SQL = SQL + AspTip + " PERÍODO : " + TxtEmiIni + " A " + TxtEmiFin + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '****************************************************************************************************************************
    Me.Caption = "Carregando Registros ..."
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_CafBensRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM " + Chr(13)
    SQL = SQL + " CafBens " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Classe IN (SELECT Classe FROM " + "T" + UsuarioCodigo + "_FiltroClasseTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + " AND " + Chr(13)
       SQL = SQL + " DataBaixa IS NULL" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + " AND " + Chr(13)
       SQL = SQL + " DataBaixa IS NOT NULL" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_CafBensRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_CafBensCalcRel" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM CafBensCalc " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM CafBensRel)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " MesAno IN (" + MesAnoBase + ")"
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
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Titulo
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("CafBensCorrMonAnual.rpt") Then Sql_CafBensCorrMonAnual
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_CafBensCorrMonAnual()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     CafBensRel.Registro," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Empresa," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrMesCdePr," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAtualBase," + Chr(13)
    SQL = SQL + "     CafBensCalcRel.VrAtualCorr," + Chr(13)
    SQL = SQL + "     CafClasse.Nome," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensRel CafBensRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_CafBensCalcRel CafBensCalcRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CafClasse CafClasse," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE CafBensRel.Registro = CafBensCalcRel.Registro" + Chr(13)
    SQL = SQL + " AND   CafBensRel.Classe = CafClasse.Codigo" + Chr(13)
    SQL = SQL + " AND   CafBensCalcRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CafBensCalcRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     CafBensCalcRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     CafBensRel.Classe ASC" + Chr(13)
End Sub
Private Sub OptAberto_Click(Value As Integer)
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
End Sub
Private Sub OptBaixado_Click(Value As Integer)
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
End Sub
Private Sub OptGeral_Click(Value As Integer)
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
End Sub
Private Sub TxtEmiIni_GotFocus()
    TxtEmiIni.SelStart = 0
    TxtEmiIni.SelLength = Len(TxtEmiIni)
End Sub
Private Sub TxtEmiIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmiIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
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
    CalcMesAno
End Sub
Private Sub TxtEmiFin_GotFocus()
    TxtEmiFin.SelStart = 0
    TxtEmiFin.SelLength = Len(TxtEmiFin)
End Sub
Private Sub TxtEmiFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmiFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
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
    CalcMesAno
End Sub
Private Sub CalcMesAno()
    MesAnoBase = ""
    MES = Mid(TxtEmiIni, 4, 2)
    Ano = Mid(TxtEmiIni, 7, 4)
100
    MesAno = MFormat(MES, "##") + "/" + MFormat(Ano, "####")
    MesAnoBase = MesAnoBase + MSqlStr(MesAno)
    If MesAno <> Mid(TxtEmiFin, 4) Then
       MES = MES + 1
       If MES = 13 Then MES = 1: Ano = Ano + 1
       MesAnoBase = MesAnoBase + ","
       GoTo 100
    End If
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
End Sub


