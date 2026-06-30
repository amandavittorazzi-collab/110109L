VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmRelSicSocRes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios do Cadastro Resumo de Solicitações , Cotações e Gerador de Pedidos"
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
   Icon            =   "FrmRelSicSocRes.frx":0000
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
         Picture         =   "FrmRelSicSocRes.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   90
         Picture         =   "FrmRelSicSocRes.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2760
         Picture         =   "FrmRelSicSocRes.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   27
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
         Height          =   4350
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   7673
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
            Height          =   3690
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
         Begin VB.ListBox ListaRegistro 
            BackColor       =   &H00E3FDFB&
            Height          =   2160
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   19
            Top             =   3555
            Width           =   3000
         End
         Begin VB.ListBox ListaRegistroSelecionado 
            BackColor       =   &H00E3FDFB&
            Height          =   2160
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   24
            Top             =   3555
            Width           =   3000
         End
         Begin VB.PictureBox CmdRegistroOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelSicSocRes.frx":0EA8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   22
            ToolTipText     =   "Filtrar"
            Top             =   4635
            Width           =   300
         End
         Begin VB.PictureBox CmdRegistroNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelSicSocRes.frx":1072
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   21
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   4335
            Width           =   300
         End
         Begin VB.PictureBox CmdRegistroTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelSicSocRes.frx":123C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   20
            ToolTipText     =   "Selecionar Todos"
            Top             =   4035
            Width           =   300
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   10
            Top             =   400
            Width           =   3000
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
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
            Picture         =   "FrmRelSicSocRes.frx":1406
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   8
            ToolTipText     =   "Filtrar"
            Top             =   1050
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelSicSocRes.frx":15D0
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   7
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   750
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelSicSocRes.frx":179A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   6
            ToolTipText     =   "Selecionar Todos"
            Top             =   450
            Width           =   300
         End
         Begin VB.PictureBox CmdUsuarioTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelSicSocRes.frx":1964
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   13
            ToolTipText     =   "Selecionar Todos"
            Top             =   1980
            Width           =   300
         End
         Begin VB.PictureBox CmdUsuarioNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelSicSocRes.frx":1B2E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   14
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   2280
            Width           =   300
         End
         Begin VB.PictureBox CmdUsuarioOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelSicSocRes.frx":1CF8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   15
            ToolTipText     =   "Filtrar"
            Top             =   2580
            Width           =   300
         End
         Begin VB.ListBox ListaUsuarioSelecionado 
            BackColor       =   &H00E3FDFB&
            Height          =   1530
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   1770
            Width           =   3000
         End
         Begin VB.ListBox ListaUsuario 
            BackColor       =   &H00E3FDFB&
            Height          =   1530
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   1770
            Width           =   3000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "REGISTROS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   18
            Top             =   3360
            Width           =   3000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   23
            Top             =   3360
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
            Left            =   3700
            TabIndex        =   16
            Top             =   1575
            Width           =   3000
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "USUÁRIO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   11
            Top             =   1575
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
            TabIndex        =   25
            Top             =   5760
            Width           =   6615
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   525
         Left            =   100
         TabIndex        =   28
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
            TabIndex        =   30
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   29
            Top             =   150
            Width           =   1400
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   32
            Top             =   150
            Width           =   120
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Emissão :"
            Height          =   210
            Left            =   105
            TabIndex        =   31
            Top             =   150
            Width           =   690
         End
      End
   End
End
Attribute VB_Name = "FrmRelSicSocRes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
'****************************************************************************************************************************
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    Me.Show
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    ListaRelatorio_Click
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
    TxtEmiIni = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtEmiFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtEmiIni.SetFocus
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
Private Sub CmdFiltro_Click()
    If ListaRelatorio.ListIndex < 0 Then
       MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
       ListaRelatorio.SetFocus
       Exit Sub
    End If
   '****************************************************************************************************************************
    CarregaEmpresa
   '****************************************************************************************************************************
    ListaUsuario.Clear
    ListaUsuarioSelecionado.Clear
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
    SQL = SQL + " Codigo IN (SELECT Empresa FROM SicSocRes WHERE Data BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + ")"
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
    ListaUsuario.Clear
    ListaUsuarioSelecionado.Clear
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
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
    ListaUsuario.Clear
    ListaUsuarioSelecionado.Clear
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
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
    ListaUsuario.Clear
    ListaUsuarioSelecionado.Clear
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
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
    ListaUsuario.Clear
    ListaUsuarioSelecionado.Clear
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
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
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroEmpresaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroEmpresaTmp" + Chr(13)
    SQL = SQL + " (Empresa   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '****************************************************************************************************************************
    Call SqlLdrCtl(UsuarioOracle, "FiltroEmpresaTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaEmpresaSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '******************************************************************************************************************
    SQL = " CREATE INDEX IX_Empresa ON " + UsuarioOracle + ".FiltroEmpresaTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaUsuario
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Usuario ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaUsuario()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaUsuario.Clear
    ListaUsuarioSelecionado.Clear
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Usuario" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " SicSocRes WHERE Data BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + " GROUP BY Usuario"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaUsuario.AddItem (TblCons("Usuario"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaUsuario_DblClick()
    Lista = ListaUsuario
    If Lista = "" Then Exit Sub
    ListaUsuario.RemoveItem (ListaUsuario.ListIndex)
    ListaUsuarioSelecionado.AddItem (Lista)
    ListaUsuario.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaUsuarioSelecionado_DblClick()
    Lista = ListaUsuarioSelecionado
    If Lista = "" Then Exit Sub
    ListaUsuario.AddItem (Lista)
    ListaUsuarioSelecionado.RemoveItem (ListaUsuarioSelecionado.ListIndex)
    ListaUsuarioSelecionado.SetFocus
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaUsuario_Click()
    LblDisp = ListaUsuario
End Sub
Private Sub ListaUsuarioSelecionado_Click()
    LblDisp = ListaUsuarioSelecionado
End Sub
Private Sub CmdUsuarioTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaUsuario.ListCount - 1
        ListaUsuarioSelecionado.AddItem (ListaUsuario.List(A))
    Next A
    ListaUsuario.Clear
    ListaUsuarioSelecionado.SetFocus
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdUsuarioNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaUsuarioSelecionado.ListCount - 1
        ListaUsuario.AddItem (ListaUsuarioSelecionado.List(A))
    Next A
    ListaUsuarioSelecionado.Clear
    ListaUsuario.SetFocus
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdUsuarioOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaUsuarioSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Usuario ...", vbInformation, "Atenção ! ! !"
        ListaUsuario.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroUsuarioTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroUsuarioTmp" + Chr(13)
    SQL = SQL + " (Usuario   VARCHAR2(30))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroUsuarioTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaUsuarioSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaUsuarioSelecionado.List(A), 30)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Usuario ON " + UsuarioOracle + ".FiltroUsuarioTmp (Usuario) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaRegistro
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Registro ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaRegistro()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Registro" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " SicSocRes " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Data BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario IN (SELECT Usuario FROM " + UsuarioOracle + ".FiltroUsuarioTmp)" + Chr(13)
    SQL = SQL + " GROUP BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaRegistro.AddItem (TblCons("Registro"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaRegistro_DblClick()
    Lista = ListaRegistro
    If Lista = "" Then Exit Sub
    ListaRegistro.RemoveItem (ListaRegistro.ListIndex)
    ListaRegistroSelecionado.AddItem (Lista)
    ListaRegistro.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaRegistroSelecionado_DblClick()
    Lista = ListaRegistroSelecionado
    If Lista = "" Then Exit Sub
    ListaRegistro.AddItem (Lista)
    ListaRegistroSelecionado.RemoveItem (ListaRegistroSelecionado.ListIndex)
    ListaRegistroSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaRegistro_Click()
    LblDisp = ListaRegistro
End Sub
Private Sub ListaRegistroSelecionado_Click()
    LblDisp = ListaRegistroSelecionado
End Sub
Private Sub CmdRegistroTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaRegistro.ListCount - 1
        ListaRegistroSelecionado.AddItem (ListaRegistro.List(A))
    Next A
    ListaRegistro.Clear
    ListaRegistroSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdRegistroNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaRegistroSelecionado.ListCount - 1
        ListaRegistro.AddItem (ListaRegistroSelecionado.List(A))
    Next A
    ListaRegistroSelecionado.Clear
    ListaRegistro.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdRegistroOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRegistroSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Registro ...", vbInformation, "Atenção ! ! !"
        ListaRegistro.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroRegistroTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroRegistroTmp" + Chr(13)
    SQL = SQL + " (Registro   VARCHAR2(10))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroRegistroTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaRegistroSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaRegistroSelecionado.List(A), 10)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + UsuarioOracle + ".FiltroRegistroTmp (Registro) COMPUTE STATISTICS NOLOGGING"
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
    '****************************************************************************************************************************
    Me.Caption = "Limpando a Tabela ..."
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".SicSocResRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Carregando Solicitações ..."
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".SicSocResRel" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM SicSocRes " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM " + UsuarioOracle + ".FiltroRegistroTmp)" + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX IX_" + UCase("SicSocResRel") + " ON " + UCase("SicSocResRel") + " (Produto)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "ANALYZE TABLE " + UsuarioOracle + ".SicSocResRel ESTIMATE STATISTICS SAMPLE 15 PERCENT"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando CadProdutoCustoRel ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadProdutoCustoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CadProdutoCustoRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM CadProdutoCusto" + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT Produto FROM SicSocResItem" + Chr(13)
    SQL = SQL + "                  WHERE Registro IN (SELECT Registro FROM " + UsuarioOracle + ".SicSocResRel)" + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " Empresa = '01'" + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " (Codigo,Data) IN (SELECT Codigo,Max(Data) FROM CadProdutoCusto" + Chr(13)
    SQL = SQL + "                   WHERE Codigo IN (SELECT Produto FROM SicSocResItem" + Chr(13)
    SQL = SQL + "                                    WHERE Registro IN (SELECT Registro FROM " + UsuarioOracle + ".SicSocResRel)" + Chr(13)
    SQL = SQL + "                                   )" + Chr(13)
    SQL = SQL + "                   AND" + Chr(13)
    SQL = SQL + "                   Empresa = '01'" + Chr(13)
    SQL = SQL + "                   AND" + Chr(13)
    SQL = SQL + "                   DATA < " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + "                   GROUP BY Codigo" + Chr(13)
    SQL = SQL + "                   )"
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
    '-------------------------------------------------------
    Me.Caption = "Gerando Relatorio..."
    '-------------------------------------------------------
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";PWD=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*******************************************************'
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '*************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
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
