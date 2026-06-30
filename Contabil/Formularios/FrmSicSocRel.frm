VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmSicSocRel 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios do Cadastro de Solitação de Compras de  Produtos "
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
   Icon            =   "FrmSicSocRel.frx":0000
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
         Picture         =   "FrmSicSocRel.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   90
         Picture         =   "FrmSicSocRel.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2760
         Picture         =   "FrmSicSocRel.frx":0B9E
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
         Begin VB.ListBox ListaAssociado 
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
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   35
            Top             =   3750
            Width           =   3000
         End
         Begin VB.ListBox ListaAssociadoSelecionado 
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
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   34
            Top             =   3750
            Width           =   3000
         End
         Begin VB.PictureBox CmdAssociadoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmSicSocRel.frx":0EA8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   33
            ToolTipText     =   "Filtrar"
            Top             =   4770
            Width           =   300
         End
         Begin VB.PictureBox CmdAssociadoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmSicSocRel.frx":1072
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   32
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   4470
            Width           =   300
         End
         Begin VB.PictureBox CmdAssociadoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmSicSocRel.frx":123C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   31
            ToolTipText     =   "Selecionar Todos"
            Top             =   4170
            Width           =   300
         End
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
            Height          =   900
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   10
            Top             =   350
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
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   5
            Top             =   350
            Width           =   3000
         End
         Begin VB.PictureBox CmdEmpresaOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmSicSocRel.frx":1406
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   8
            ToolTipText     =   "Filtrar"
            Top             =   960
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmSicSocRel.frx":15D0
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   7
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   660
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmSicSocRel.frx":179A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   6
            ToolTipText     =   "Selecionar Todos"
            Top             =   360
            Width           =   300
         End
         Begin VB.PictureBox CmdTabelaTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmSicSocRel.frx":1964
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   13
            ToolTipText     =   "Selecionar Todos"
            Top             =   1890
            Width           =   300
         End
         Begin VB.PictureBox CmdTabelaNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmSicSocRel.frx":1B2E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   14
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   2190
            Width           =   300
         End
         Begin VB.PictureBox CmdTabelaOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmSicSocRel.frx":1CF8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   15
            ToolTipText     =   "Filtrar"
            Top             =   2490
            Width           =   300
         End
         Begin VB.ListBox ListaTabelaSelecionado 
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
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   1480
            Width           =   3000
         End
         Begin VB.ListBox ListaTabela 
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
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   1480
            Width           =   3000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "ASSOCIADO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   37
            Top             =   3540
            Width           =   3000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3680
            TabIndex        =   36
            Top             =   3540
            Width           =   3000
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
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
            Caption         =   "EMPRESA"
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
            Caption         =   "SELECIONADOS"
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
            Caption         =   "TABELA"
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
            Height          =   210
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
         Begin Threed.SSOption OptLiberado 
            Height          =   225
            Left            =   1560
            TabIndex        =   28
            Top             =   180
            Width           =   1400
            _Version        =   65536
            _ExtentX        =   2469
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Liberado"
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
Attribute VB_Name = "FrmSicSocRel"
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
    'Screen.MousePointer = vbHourglass
    'SQL = " SELECT MIN(DataBase) AS DataBase " + Chr(13)
    'SQL = SQL + " FROM " + Chr(13)
    'SQL = SQL + " SicSoc " + Chr(13)
    'Set TblCons = AbreTabela.SqlSELECT(SQL)
    'TxtEmiIni = Format(TblCons("DataBase"), "DD/MM/YYYY")
    'Set TblCons = Nothing
    '****************************************************************************************************************************
    'SQL = " SELECT MIN(DataBase) AS DataBase " + Chr(13)
    'SQL = SQL + " FROM " + Chr(13)
    'SQL = SQL + " SicSoc " + Chr(13)
    'Set TblCons = AbreTabela.SqlSELECT(SQL)
    'TxtEmiFin = Format(TblCons("DataBase"), "DD/MM/YYYY")
    'Set TblCons = Nothing
    'Screen.MousePointer = 0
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
'*********************************************************************************************************************************
'************************************************** FILTRAR **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    CarregaEmpresa
    '****************************************************************************************************************************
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
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Fantasia " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Empresa FROM SicSoc " + Chr(13)
    SQL = SQL + "            WHERE  Data BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    If OptAberto.Value = True Then
        SQL = SQL + "               AND   LiberadoOk IS NULL)" + Chr(13)
    End If
    If OptLiberado.Value = True Then
        SQL = SQL + "               AND   LiberadoOk IS NOT NULL)" + Chr(13)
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
    ListaTabela.Clear
    ListaTabelaSelecionado.Clear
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
    ListaTabela.Clear
    ListaTabelaSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresa_Click()
    LblDisp = ListaEmpresa
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresaSelecionado_Click()
    LblDisp = ListaEmpresaSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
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
    LimpaLista ("Empresa")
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
    LimpaLista ("Empresa")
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
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Empresa ON " + UsuarioOracle + ".FiltroEmpresaTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaTabela
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** TABELA ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaTabela()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista ("Tabela")
    '****************************************************************************************************************************
    SQL = " SELECT Registro,Descricao " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " SicCotVinc" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Tabela FROM SicSoc " + Chr(13)
    SQL = SQL + "            WHERE Data BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + "            AND   Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
        SQL = SQL + "               AND LiberadoOk IS NULL)" + Chr(13)
    End If
    If OptLiberado.Value = True Then
        SQL = SQL + "               AND LiberadoOk IS NOT NULL)" + Chr(13)
    End If
    If OptGeral.Value = True Then
        SQL = SQL + ")" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Registro,Descricao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaTabela.AddItem (TblCons("Registro") + " " + Left(TblCons("Descricao") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaTabela_DblClick()
    Lista = ListaTabela
    If Lista = "" Then Exit Sub
    ListaTabela.RemoveItem (ListaTabela.ListIndex)
    ListaTabelaSelecionado.AddItem (Lista)
    ListaTabela.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaTabelaSelecionado_DblClick()
    Lista = ListaTabelaSelecionado
    If Lista = "" Then Exit Sub
    ListaTabela.AddItem (Lista)
    ListaTabelaSelecionado.RemoveItem (ListaTabelaSelecionado.ListIndex)
    ListaTabelaSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaTabela_Click()
    LblDisp = ListaTabela
    '****************************************************************************************************************************
    LimpaLista ("Tabela")
    '****************************************************************************************************************************
End Sub
Private Sub ListaTabelaSelecionado_Click()
    LblDisp = ListaTabelaSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Tabela")
    '****************************************************************************************************************************
End Sub
Private Sub CmdTabelaTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaTabela.ListCount - 1
        ListaTabelaSelecionado.AddItem (ListaTabela.List(A))
    Next A
    ListaTabela.Clear
    ListaTabelaSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Tabela")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdTabelaNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaTabelaSelecionado.ListCount - 1
        ListaTabela.AddItem (ListaTabelaSelecionado.List(A))
    Next A
    ListaTabelaSelecionado.Clear
    ListaTabela.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Tabela")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdTabelaOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaTabelaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Tabela ...", vbInformation, "Atenção ! ! !"
        ListaTabela.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroTabelaTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroTabelaTmp" + Chr(13)
    SQL = SQL + " (Tabela   VARCHAR2(3))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroTabelaTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaTabelaSelecionado.ListCount - 1
        Print #SqlLdrBuf, Left(ListaTabelaSelecionado.List(A), 3)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Tabela ON " + UsuarioOracle + ".FiltroTabelaTmp (Tabela) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaAssociado
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** ASSOCIADO ********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaAssociado()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadAssociado" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Associado FROM SicSoc " + Chr(13)
    SQL = SQL + "            WHERE Data BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + "            AND   Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "            AND   Tabela IN (SELECT Tabela FROM " + UsuarioOracle + ".FiltroTabelaTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
        SQL = SQL + "               AND LiberadoOk IS NULL)" + Chr(13)
    End If
    If OptLiberado.Value = True Then
        SQL = SQL + "               AND LiberadoOk IS NOT NULL)" + Chr(13)
    End If
    If OptGeral.Value = True Then
        SQL = SQL + ")" + Chr(13)
    End If
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaAssociado.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaAssociado_DblClick()
    Lista = ListaAssociado
    If Lista = "" Then Exit Sub
    ListaAssociado.RemoveItem (ListaAssociado.ListIndex)
    ListaAssociadoSelecionado.AddItem (Lista)
    ListaAssociado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
End Sub
Private Sub ListaAssociadoSelecionado_DblClick()
    Lista = ListaAssociadoSelecionado
    If Lista = "" Then Exit Sub
    ListaAssociado.AddItem (Lista)
    ListaAssociadoSelecionado.RemoveItem (ListaAssociadoSelecionado.ListIndex)
    ListaAssociadoSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
End Sub
Private Sub ListaAssociado_Click()
    LblDisp = ListaAssociado
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
End Sub
Private Sub ListaAssociadoSelecionado_Click()
    LblDisp = ListaAssociadoSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
End Sub
Private Sub CmdAssociadoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaAssociado.ListCount - 1
        ListaAssociadoSelecionado.AddItem (ListaAssociado.List(A))
    Next A
    ListaAssociado.Clear
    ListaAssociadoSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdAssociadoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaAssociadoSelecionado.ListCount - 1
        ListaAssociado.AddItem (ListaAssociadoSelecionado.List(A))
    Next A
    ListaAssociadoSelecionado.Clear
    ListaAssociado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdAssociadoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaAssociadoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Associado ...", vbInformation, "Atenção ! ! !"
        ListaAssociado.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroAssociadoTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroAssociadoTmp" + Chr(13)
    SQL = SQL + " (Associado   VARCHAR2(4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroAssociadoTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaAssociadoSelecionado.ListCount - 1
        Print #SqlLdrBuf, Left(ListaAssociadoSelecionado.List(A), 4)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Associado ON " + UsuarioOracle + ".FiltroAssociadoTmp (Associado) COMPUTE STATISTICS NOLOGGING"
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
    SQL = "DROP TABLE " + UsuarioOracle + ".SicSocRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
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
        SQL = "INSERT INTO " + UsuarioOracle + ".WorkEmpObs"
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
    SQL = "CREATE TABLE " + UsuarioOracle + ".SicSocRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM SicSoc " + Chr(13)
    SQL = SQL + " WHERE Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + " AND   Tabela IN (SELECT Tabela FROM " + UsuarioOracle + ".FiltroTabelaTmp" + ")" + Chr(13)
    SQL = SQL + " AND   Associado IN (SELECT Associado FROM " + UsuarioOracle + ".FiltroAssociadoTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
        SQL = SQL + " AND   LiberadoOk IS NULL" + Chr(13)
    End If
    If OptLiberado.Value = True Then
        SQL = SQL + " AND LiberadoOk IS NOT NULL" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + UsuarioOracle + ".SicSocRel (Registro) COMPUTE STATISTICS NOLOGGING"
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
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";PWD=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
Private Sub OptAberto_Click(Value As Integer)
    LimpaLista ("Geral")
End Sub
Private Sub OptLiberado_Click(Value As Integer)
    LimpaLista ("Geral")
End Sub
Private Sub OptGeral_Click(Value As Integer)
    LimpaLista ("Geral")
End Sub
Function LimpaLista(ByVal Lista As String)
    If UCase(Lista) = UCase("Associado") Then Exit Function
    ListaAssociado.Clear
    ListaAssociadoSelecionado.Clear
    If UCase(Lista) = UCase("Tabela") Then Exit Function
    ListaTabela.Clear
    ListaTabelaSelecionado.Clear
    If UCase(Lista) = UCase("Empresa") Then Exit Function
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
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
    CalcMesAno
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
    CalcMesAno
End Sub
Private Sub CalcMesAno()
    MesAnoBase = ""
    Mes = Mid(TxtEmiIni, 4, 2)
    Ano = Mid(TxtEmiIni, 7, 4)
100
    MesAno = MFormat(Mes, "##") + "/" + MFormat(Ano, "####")
    MesAnoBase = MesAnoBase + MSqlStr(MesAno)
    If MesAno <> Mid(TxtEmiFin, 4) Then
        Mes = Mes + 1
        If Mes = 13 Then Mes = 1: Ano = Ano + 1
        MesAnoBase = MesAnoBase + ","
        GoTo 100
    End If
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
