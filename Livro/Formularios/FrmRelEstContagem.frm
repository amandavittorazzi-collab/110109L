VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmRelEstContagem 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios do Cadastro de Contagens/Balanço/Inventário"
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
   Icon            =   "FrmRelEstContagem.frx":0000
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
      Begin VB.CheckBox ChkFiltro 
         Caption         =   "UTILIZAR FILTRO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   1260
         TabIndex        =   55
         Top             =   4890
         Value           =   1  'Checked
         Width           =   2265
      End
      Begin VB.CommandButton CmdFiltrar 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmRelEstContagem.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   54
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5190
         Width           =   4400
      End
      Begin VB.TextBox TxtRegFim 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3075
         MaxLength       =   10
         TabIndex        =   6
         Top             =   3480
         Width           =   1200
      End
      Begin VB.TextBox TxtRegIni 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1170
         MaxLength       =   10
         TabIndex        =   4
         Top             =   3480
         Width           =   1200
      End
      Begin VB.TextBox TxtDatIni 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1170
         MaxLength       =   10
         TabIndex        =   8
         Top             =   3765
         Width           =   1200
      End
      Begin VB.TextBox TxtDatFim 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3075
         MaxLength       =   10
         TabIndex        =   10
         Top             =   3765
         Width           =   1200
      End
      Begin VB.Frame Frame1 
         Height          =   705
         Left            =   100
         TabIndex        =   11
         Top             =   4110
         Width           =   4400
         Begin VB.CheckBox ChkLiberado 
            Caption         =   "Registros Liberado"
            ForeColor       =   &H00C00000&
            Height          =   285
            Left            =   120
            TabIndex        =   13
            Top             =   360
            Width           =   1965
         End
         Begin VB.CheckBox ChkEfetivado 
            Caption         =   "Registros Efetivados"
            ForeColor       =   &H00C000C0&
            Height          =   285
            Left            =   2220
            TabIndex        =   14
            Top             =   240
            Width           =   2025
         End
         Begin VB.CheckBox ChkAtivo 
            Caption         =   "Produtos Ativos"
            ForeColor       =   &H00008000&
            Height          =   285
            Left            =   120
            TabIndex        =   12
            Top             =   150
            Width           =   1635
         End
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmRelEstContagem.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   52
         Top             =   5840
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmRelEstContagem.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   53
         Top             =   5840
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
         Height          =   3210
         Left            =   100
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4400
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   5662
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
            Height          =   2700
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
         TabIndex        =   15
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
         Begin VB.PictureBox CmdProdutoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":0EA8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   48
            ToolTipText     =   "Filtrar"
            Top             =   5320
            Width           =   300
         End
         Begin VB.ListBox ListaProdutoSelecionado 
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
            TabIndex        =   50
            Top             =   4815
            Width           =   3000
         End
         Begin VB.ListBox ListaProduto 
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
            TabIndex        =   45
            Top             =   4815
            Width           =   3000
         End
         Begin VB.PictureBox CmdProdutoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":1072
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   47
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   5025
            Width           =   300
         End
         Begin VB.PictureBox CmdProdutoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":123C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   46
            ToolTipText     =   "Selecionar Todos"
            Top             =   4725
            Width           =   300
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
            Height          =   900
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   22
            Top             =   400
            Width           =   3000
         End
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
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   400
            Width           =   3000
         End
         Begin VB.PictureBox CmdGrupoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":1406
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   20
            ToolTipText     =   "Filtrar"
            Top             =   930
            Width           =   300
         End
         Begin VB.PictureBox CmdGrupoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":15D0
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   19
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   630
            Width           =   300
         End
         Begin VB.PictureBox CmdGrupoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":179A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   18
            ToolTipText     =   "Selecionar Todos"
            Top             =   330
            Width           =   300
         End
         Begin VB.PictureBox CmdSetorTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":1964
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   39
            ToolTipText     =   "Selecionar Todos"
            Top             =   3615
            Width           =   300
         End
         Begin VB.PictureBox CmdSetorNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":1B2E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   40
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   3915
            Width           =   300
         End
         Begin VB.PictureBox CmdEspecificacaoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":1CF8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   32
            ToolTipText     =   "Selecionar Todos"
            Top             =   2550
            Width           =   300
         End
         Begin VB.PictureBox CmdEspecificacaoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":1EC2
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   33
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   2850
            Width           =   300
         End
         Begin VB.PictureBox CmdEspecificacaoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":208C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   34
            ToolTipText     =   "Filtrar"
            Top             =   3150
            Width           =   300
         End
         Begin VB.PictureBox CmdClasseTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":2256
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   25
            ToolTipText     =   "Selecionar Todos"
            Top             =   1500
            Width           =   300
         End
         Begin VB.PictureBox CmdClasseNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":2420
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   26
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   1800
            Width           =   300
         End
         Begin VB.PictureBox CmdClasseOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":25EA
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   27
            ToolTipText     =   "Filtrar"
            Top             =   2100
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
            Height          =   900
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   29
            Top             =   1500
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
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   24
            Top             =   1500
            Width           =   3000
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
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   31
            Top             =   2595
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
            TabIndex        =   36
            Top             =   2595
            Width           =   3000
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
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   38
            Top             =   3705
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
            TabIndex        =   43
            Top             =   3705
            Width           =   3000
         End
         Begin VB.PictureBox CmdSetorOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelEstContagem.frx":27B4
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   41
            ToolTipText     =   "Filtrar"
            Top             =   4200
            Width           =   300
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   49
            Top             =   4620
            Width           =   3000
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "PRODUTOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   44
            Top             =   4620
            Width           =   3000
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   21
            Top             =   165
            Width           =   3000
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "GRUPO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   16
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
            TabIndex        =   28
            Top             =   1305
            Width           =   3000
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "CLASSE"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   23
            Top             =   1305
            Width           =   3000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "ESPECIFICAÇÃO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   30
            Top             =   2385
            Width           =   3000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   35
            Top             =   2385
            Width           =   3000
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SETOR"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   37
            Top             =   3510
            Width           =   3000
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   42
            Top             =   3510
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
            TabIndex        =   51
            Top             =   5760
            Width           =   6615
         End
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   2670
         TabIndex        =   5
         Top             =   3480
         Width           =   120
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Registro :"
         Height          =   210
         Left            =   270
         TabIndex        =   3
         Top             =   3480
         Width           =   690
      End
      Begin VB.Label LblEmissao 
         AutoSize        =   -1  'True
         Caption         =   "Data :"
         Height          =   210
         Left            =   270
         TabIndex        =   7
         Top             =   3765
         Width           =   420
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   2670
         TabIndex        =   9
         Top             =   3765
         Visible         =   0   'False
         Width           =   120
      End
   End
End
Attribute VB_Name = "FrmRelEstContagem"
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
    TxtSuperior = "0"
    TxtInferior = "99999"
    TxtEstoque = "0"
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    SQL = "SELECT Min(Registro) FROM EstContagem"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    TxtRegIni = TblCons(0)
    Set TblCons = Nothing
    SQL = "SELECT Max(Registro) FROM EstContagem"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    TxtRegFim = TblCons(0)
    Set TblCons = Nothing
    '**********************************************************
    '**********************************************************
    SQL = "SELECT Min(Data) FROM EstContagem"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    TxtDatIni = TblCons(0)
    Set TblCons = Nothing
    SQL = "SELECT Max(Data) FROM EstContagem"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    TxtDatFim = TblCons(0)
    Set TblCons = Nothing
    '**********************************************************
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
Private Sub ChkTabPre_Click()
    If ChkTabPre.Value = 1 Then
        FraTabela.Visible = True
        CmdImpOK.Enabled = True
    Else
        FraTabela.Visible = False
        CmdImpOK.Enabled = False
    End If
End Sub
Private Function LimparLista(Lista As String)
    If UCase(Lista) = UCase("Produto") Then Exit Function
    ListaProduto.Clear
    ListaProdutoSelecionado.Clear
    If UCase(Lista) = UCase("Setor") Then Exit Function
    ListaSetor.Clear
    ListaSetorSelecionado.Clear
    If UCase(Lista) = UCase("Especificacao") Then Exit Function
    ListaEspecificacao.Clear
    ListaEspecificacaoSelecionado.Clear
    If UCase(Lista) = UCase("Classe") Then Exit Function
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    If UCase(Lista) = UCase("Grupo") Then Exit Function
    ListaGrupo.Clear
    ListaGrupoSelecionado.Clear
    If UCase(Lista) = UCase("Empresa") Then Exit Function
End Function
'*********************************************************************************************************************************
'************************************************** Filtrar **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltrar_Click()
    If ListaRelatorio.ListIndex < 0 Then
        '  MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
       ' ListaRelatorio.SetFocus
      '  Exit Sub
    End If
   '****************************************************************************************************************************
    CarregaGrupo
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
    SQL = SQL + " GROUP BY Nome,Codigo"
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
Private Sub ListaGrupo_DblClick()
    Lista = ListaGrupo
    If Lista = "" Then Exit Sub
    ListaGrupo.RemoveItem (ListaGrupo.ListIndex)
    ListaGrupoSelecionado.AddItem (Lista)
    LimparLista ("Grupo")
    ListaGrupo.SetFocus
End Sub
Private Sub ListaGrupoSelecionado_DblClick()
    Lista = ListaGrupoSelecionado
    If Lista = "" Then Exit Sub
    ListaGrupo.AddItem (Lista)
    ListaGrupoSelecionado.RemoveItem (ListaGrupoSelecionado.ListIndex)
    ListaGrupo.AddItem (Lista)
    LimparLista ("Grupo")
    ListaGrupoSelecionado.SetFocus
End Sub
Private Sub ListaGrupo_Click()
    LblDisp = ListaGrupo
End Sub
Private Sub ListaGrupoSelecionado_Click()
    LblDisp = ListaGrupoSelecionado
End Sub
Private Sub CmdGrupoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaGrupo.ListCount - 1
        ListaGrupoSelecionado.AddItem (ListaGrupo.List(A))
    Next A
    LimparLista ("Grupo")
    ListaGrupo.Clear
    ListaGrupoSelecionado.SetFocus
End Sub
Private Sub CmdGrupoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaGrupoSelecionado.ListCount - 1
        ListaGrupo.AddItem (ListaGrupoSelecionado.List(A))
    Next A
    LimparLista ("Grupo")
    ListaGrupoSelecionado.Clear
    ListaGrupo.SetFocus
End Sub
Private Sub CmdGrupoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaGrupoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Grupo ...", vbInformation, "Atenção ! ! !"
        ListaGrupo.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroGrupoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroGrupoTmp" + Chr(13)
    SQL = SQL + " (Grupo   VARCHAR2(5))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '****************************************************************************************************************************
    Call SqlLdrCtl(UsuarioOracle, "FiltroGrupoTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaGrupoSelecionado.ListCount - 1
       Print #SqlLdrBuf, Right(ListaGrupoSelecionado.List(A), 5)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '******************************************************************************************************************
    SQL = " CREATE INDEX IX_Grupo ON " + UsuarioOracle + ".FiltroGrupoTmp (Grupo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaClasse
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    ListaEspecificacao.Clear
    ListaEspecificacaoSelecionado.Clear
    ListaSetor.Clear
    ListaSetor.Clear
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
    SQL = " SELECT CadProdutoClasse.Codigo AS Codigo,CadProdutoClasse.Nome AS Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoClasse,CadProduto " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    If ChkAtivo.Value = 1 Then
        SQL = SQL + " CadProduto.Ativo IS NOT NULL " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
    End If
    SQL = SQL + " CadProdutoClasse.Codigo = CadProduto.Classe" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Grupo IN (SELECT Grupo FROM " + UsuarioOracle + ".FiltroGrupoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Codigo IN (" + Chr(13)
    SQL = SQL + "                       SELECT EstContagemItem.Produto " + Chr(13)
    SQL = SQL + "                       FROM " + Chr(13)
    SQL = SQL + "                       EstContagem , EstContagemItem " + Chr(13)
    SQL = SQL + "                       WHERE " + Chr(13)
    SQL = SQL + "                       EstContagem.Registro = EstContagemItem.Registro " + Chr(13)
    SQL = SQL + "                       AND " + Chr(13)
    SQL = SQL + "                       EstContagem.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    If ChkLiberado.Value = 1 Then
        SQL = SQL + "                   AND " + Chr(13)
        SQL = SQL + "                   EstContagem.LiberadoOk IS NOT NULL " + Chr(13)
    End If
    If ChkEfetivado.Value = 1 Then
        SQL = SQL + "                   AND " + Chr(13)
        SQL = SQL + "                   EstContagem.EfetivadoOk IS NOT NULL " + Chr(13)
    End If
    SQL = SQL + "                      )" + Chr(13)
    SQL = SQL + " GROUP BY CadProdutoClasse.Nome,CadProdutoClasse.Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaClasse.AddItem (Left(TblCons("Nome") + Space(30), 30) + " " + TblCons("Codigo"))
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
    LimparLista ("Classe")
    ListaClasse.SetFocus
End Sub
Private Sub ListaClasseSelecionado_DblClick()
    Lista = ListaClasseSelecionado
    If Lista = "" Then Exit Sub
    ListaClasse.AddItem (Lista)
    ListaClasseSelecionado.RemoveItem (ListaClasseSelecionado.ListIndex)
    ListaClasse.AddItem (Lista)
    LimparLista ("Classe")
    ListaClasseSelecionado.SetFocus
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
    LimparLista ("Classe")
    ListaClasse.Clear
    ListaClasseSelecionado.SetFocus
End Sub
Private Sub CmdClasseNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaClasseSelecionado.ListCount - 1
        ListaClasse.AddItem (ListaClasseSelecionado.List(A))
    Next A
    LimparLista ("Classe")
    ListaClasseSelecionado.Clear
    ListaClasse.SetFocus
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
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroClasseTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroClasseTmp" + Chr(13)
    SQL = SQL + " (Classe   VARCHAR2(5))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroClasseTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaClasseSelecionado.ListCount - 1
       Print #SqlLdrBuf, Right(ListaClasseSelecionado.List(A), 5)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classe ON " + UsuarioOracle + ".FiltroClasseTmp (Classe) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaEspecificacao
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    ListaSetor.Clear
    ListaSetor.Clear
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
    SQL = " SELECT CadProdutoEspecificacao.Codigo AS Codigo,CadProdutoEspecificacao.Nome AS Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoEspecificacao,CadProduto " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    If ChkAtivo.Value = 1 Then
        SQL = SQL + " CadProduto.Ativo IS NOT NULL " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
    End If
    SQL = SQL + " CadProdutoEspecificacao.Codigo=CadProduto.Especificacao" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Grupo IN (SELECT Grupo FROM " + UsuarioOracle + ".FiltroGrupoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Classe IN (SELECT Classe FROM " + UsuarioOracle + ".FiltroClasseTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Codigo IN (" + Chr(13)
    SQL = SQL + "                       SELECT EstContagemItem.Produto " + Chr(13)
    SQL = SQL + "                       FROM " + Chr(13)
    SQL = SQL + "                       EstContagem , EstContagemItem " + Chr(13)
    SQL = SQL + "                       WHERE " + Chr(13)
    SQL = SQL + "                       EstContagem.Registro = EstContagemItem.Registro " + Chr(13)
    SQL = SQL + "                       AND " + Chr(13)
    SQL = SQL + "                       EstContagem.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    If ChkLiberado.Value = 1 Then
        SQL = SQL + "                   AND " + Chr(13)
        SQL = SQL + "                   EstContagem.LiberadoOk IS NOT NULL " + Chr(13)
    End If
    If ChkEfetivado.Value = 1 Then
        SQL = SQL + "                   AND " + Chr(13)
        SQL = SQL + "                   EstContagem.EfetivadoOk IS NOT NULL " + Chr(13)
    End If
    SQL = SQL + "                      )" + Chr(13)
    SQL = SQL + " GROUP BY CadProdutoEspecificacao.Nome,CadProdutoEspecificacao.Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEspecificacao.AddItem (Left(TblCons("Nome") + Space(30), 30) + " " + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ListaEspecificacao_DblClick()
    Lista = ListaEspecificacao
    If Lista = "" Then Exit Sub
    ListaEspecificacao.RemoveItem (ListaEspecificacao.ListIndex)
    ListaEspecificacaoSelecionado.AddItem (Lista)
    LimparLista ("Especificacao")
    ListaEspecificacao.SetFocus
End Sub
Private Sub ListaEspecificacaoSelecionado_DblClick()
    Lista = ListaEspecificacaoSelecionado
    If Lista = "" Then Exit Sub
    ListaEspecificacao.AddItem (Lista)
    ListaEspecificacaoSelecionado.RemoveItem (ListaEspecificacaoSelecionado.ListIndex)
    ListaEspecificacao.AddItem (Lista)
    LimparLista ("Especificacao")
    ListaEspecificacaoSelecionado.SetFocus
End Sub
Private Sub ListaEspecificacao_Click()
    LblDisp = ListaEspecificacao
End Sub
Private Sub ListaEspecificacaoSelecionado_Click()
    LblDisp = ListaEspecificacaoSelecionado
End Sub
Private Sub CmdEspecificacaoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEspecificacao.ListCount - 1
        ListaEspecificacaoSelecionado.AddItem (ListaEspecificacao.List(A))
    Next A
    LimparLista ("Especificacao")
    ListaEspecificacao.Clear
    ListaEspecificacaoSelecionado.SetFocus
End Sub
Private Sub CmdEspecificacaoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEspecificacaoSelecionado.ListCount - 1
        ListaEspecificacao.AddItem (ListaEspecificacaoSelecionado.List(A))
    Next A
    LimparLista ("Especificacao")
    ListaEspecificacaoSelecionado.Clear
    ListaEspecificacao.SetFocus
End Sub
Private Sub CmdEspecificacaoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaEspecificacaoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Especificacao ...", vbInformation, "Atenção ! ! !"
        ListaEspecificacao.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroEspecificacaoTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroEspecificacaoTmp" + Chr(13)
    SQL = SQL + " (Especificacao   VARCHAR2(3))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroEspecificacaoTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaEspecificacaoSelecionado.ListCount - 1
       Print #SqlLdrBuf, Right(ListaEspecificacaoSelecionado.List(A), 3)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '******************************************************************************************************************
    SQL = " CREATE INDEX Especificacao ON " + UsuarioOracle + ".FiltroEspecificacaoTmp (Especificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaSetor
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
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
    SQL = " SELECT CadProdutoSetor.Codigo AS Codigo,CadProdutoSetor.Nome AS Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoSetor,CadProduto " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    If ChkAtivo.Value = 1 Then
        SQL = SQL + " CadProduto.Ativo IS NOT NULL " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
    End If
    SQL = SQL + " CadProdutoSetor.Codigo=CadProduto.Setor" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Grupo IN (SELECT Grupo FROM " + UsuarioOracle + ".FiltroGrupoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Classe IN (SELECT Classe FROM " + UsuarioOracle + ".FiltroClasseTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Especificacao IN (SELECT Especificacao FROM " + UsuarioOracle + ".FiltroEspecificacaoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Codigo IN (" + Chr(13)
    SQL = SQL + "                       SELECT EstContagemItem.Produto " + Chr(13)
    SQL = SQL + "                       FROM " + Chr(13)
    SQL = SQL + "                       EstContagem , EstContagemItem " + Chr(13)
    SQL = SQL + "                       WHERE " + Chr(13)
    SQL = SQL + "                       EstContagem.Registro = EstContagemItem.Registro " + Chr(13)
    SQL = SQL + "                       AND " + Chr(13)
    SQL = SQL + "                       EstContagem.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    If ChkLiberado.Value = 1 Then
        SQL = SQL + "                   AND " + Chr(13)
        SQL = SQL + "                   EstContagem.LiberadoOk IS NOT NULL " + Chr(13)
    End If
    If ChkEfetivado.Value = 1 Then
        SQL = SQL + "                   AND " + Chr(13)
        SQL = SQL + "                   EstContagem.EfetivadoOk IS NOT NULL " + Chr(13)
    End If
    SQL = SQL + "                      )" + Chr(13)
    SQL = SQL + " GROUP BY CadProdutoSetor.Nome,CadProdutoSetor.Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaSetor.AddItem (Left(TblCons("Nome") + Space(30), 30) + " " + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ListaSetor_DblClick()
    Lista = ListaSetor
    If Lista = "" Then Exit Sub
    ListaSetor.RemoveItem (ListaSetor.ListIndex)
    ListaSetorSelecionado.AddItem (Lista)
    LimparLista ("Setor")
    ListaSetor.SetFocus
End Sub
Private Sub ListaSetorSelecionado_DblClick()
    Lista = ListaSetorSelecionado
    If Lista = "" Then Exit Sub
    ListaSetor.AddItem (Lista)
    ListaSetorSelecionado.RemoveItem (ListaSetorSelecionado.ListIndex)
    LimparLista ("Setor")
    ListaSetorSelecionado.SetFocus
End Sub
Private Sub ListaSetor_Click()
    LblDisp = ListaSetor
End Sub
Private Sub ListaSetorSelecionado_Click()
    LblDisp = ListaSetorSelecionado
End Sub
Private Sub CmdSetorTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaSetor.ListCount - 1
        ListaSetorSelecionado.AddItem (ListaSetor.List(A))
    Next A
    LimparLista ("Setor")
    ListaSetor.Clear
    ListaSetorSelecionado.SetFocus
End Sub
Private Sub CmdSetorNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaSetorSelecionado.ListCount - 1
        ListaSetor.AddItem (ListaSetorSelecionado.List(A))
    Next A
    LimparLista ("Setor")
    ListaSetorSelecionado.Clear
    ListaSetor.SetFocus
End Sub
Private Sub CmdSetorOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaSetorSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Setor ...", vbInformation, "Atenção ! ! !"
        ListaSetor.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroSetorTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroSetorTmp" + Chr(13)
    SQL = SQL + " (Setor   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroSetorTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaSetorSelecionado.ListCount - 1
       Print #SqlLdrBuf, Right(ListaSetorSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '******************************************************************************************************************
    SQL = " CREATE INDEX Setor ON " + UsuarioOracle + ".FiltroSetorTmp (Setor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaProduto
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Produto ************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaProduto()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaProduto.Clear
    ListaProdutoSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT CadProduto.Codigo AS Codigo,CadProduto.Nome AS Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProduto " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    If ChkAtivo.Value = 1 Then
        SQL = SQL + " CadProduto.Ativo IS NOT NULL " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
    End If
    SQL = SQL + " CadProduto.Grupo IN (SELECT Grupo FROM " + UsuarioOracle + ".FiltroGrupoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Classe IN (SELECT Classe FROM " + UsuarioOracle + ".FiltroClasseTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Especificacao IN (SELECT Especificacao FROM " + UsuarioOracle + ".FiltroEspecificacaoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CadProduto.Setor IN (SELECT Setor FROM " + UsuarioOracle + ".FiltroSetorTmp)" + Chr(13)
    SQL = SQL + "                       AND " + Chr(13)
    SQL = SQL + " CadProduto.Codigo IN (" + Chr(13)
    SQL = SQL + "                       SELECT EstContagemItem.Produto " + Chr(13)
    SQL = SQL + "                       FROM " + Chr(13)
    SQL = SQL + "                       EstContagem , EstContagemItem " + Chr(13)
    SQL = SQL + "                       WHERE " + Chr(13)
    SQL = SQL + "                       EstContagem.Registro = EstContagemItem.Registro " + Chr(13)
    SQL = SQL + "                       AND " + Chr(13)
    SQL = SQL + "                       EstContagem.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    If ChkLiberado.Value = 1 Then
        SQL = SQL + "                   AND " + Chr(13)
        SQL = SQL + "                   EstContagem.LiberadoOk IS NOT NULL " + Chr(13)
    End If
    If ChkEfetivado.Value = 1 Then
        SQL = SQL + "                   AND " + Chr(13)
        SQL = SQL + "                   EstContagem.EfetivadoOk IS NOT NULL " + Chr(13)
    End If
    SQL = SQL + "                      )" + Chr(13)
    SQL = SQL + " GROUP BY CadProduto.Nome,CadProduto.Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaProduto.AddItem (Left(TblCons("Nome") + Space(40), 40) + " " + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ListaProduto_DblClick()
    Lista = ListaProduto
    If Lista = "" Then Exit Sub
    ListaProduto.RemoveItem (ListaProduto.ListIndex)
    ListaProdutoSelecionado.AddItem (Lista)
    LimparLista ("Produto")
    ListaProduto.SetFocus
End Sub
Private Sub ListaProdutoSelecionado_DblClick()
    Lista = ListaProdutoSelecionado
    If Lista = "" Then Exit Sub
    ListaProduto.AddItem (Lista)
    ListaProdutoSelecionado.RemoveItem (ListaProdutoSelecionado.ListIndex)
    LimparLista ("Produto")
    ListaProdutoSelecionado.SetFocus
End Sub
Private Sub ListaProduto_Click()
    LblDisp = ListaProduto
End Sub
Private Sub ListaProdutoSelecionado_Click()
    LblDisp = ListaProdutoSelecionado
End Sub
Private Sub CmdProdutoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaProduto.ListCount - 1
        ListaProdutoSelecionado.AddItem (ListaProduto.List(A))
    Next A
    LimparLista ("Produto")
    ListaProduto.Clear
    ListaProdutoSelecionado.SetFocus
End Sub
Private Sub CmdProdutoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaProdutoSelecionado.ListCount - 1
        ListaProduto.AddItem (ListaProdutoSelecionado.List(A))
    Next A
    LimparLista ("Produto")
    ListaProdutoSelecionado.Clear
    ListaProduto.SetFocus
End Sub
Private Sub CmdProdutoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaProdutoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Produto ...", vbInformation, "Atenção ! ! !"
        ListaProduto.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroProdutoTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroProdutoTmp" + Chr(13)
    SQL = SQL + " (Produto   VARCHAR2(7))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroProdutoTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaProdutoSelecionado.ListCount - 1
       Print #SqlLdrBuf, Right(ListaProdutoSelecionado.List(A), 7)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '******************************************************************************************************************
    SQL = " CREATE INDEX Produto ON " + UsuarioOracle + ".FiltroProdutoTmp (Produto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdImpOK.Enabled = True
    '****************************************************************************************************************************
End Sub
'****************************************************************************************************************************
'****************************************************************************************************************************
'****************************************************************************************************************************
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    If ListaProdutoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Produto...", vbInformation, "Atenção ! ! !"
        ListaProdutoSelecionado.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Criando arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".EstContagemRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".EstContagemRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * FROM EstContagem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Registro BETWEEN  " + AspTip + TxtRegIni + AspTip + Chr(13) + " AND " + AspTip + TxtRegFim + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "  Data BETWEEN  " + MSqlDat(TxtDatIni) + " AND " + MSqlDat(TxtDatFim) + Chr(13)
    If ChkEfetivado.Value = 1 Then
        SQL = SQL + "           AND " + Chr(13)
        SQL = SQL + "           EfetivadoOk IS NOT NULL" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_EstContagemRel ON " + UsuarioOracle + ".EstContagemRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".EstContagemItemRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".EstContagemItemRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * FROM EstContagemItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    If ChkFiltro.Value = 1 Then
        SQL = SQL + " Produto IN (SELECT Produto FROM " + UsuarioOracle + ".FiltroProdutoTmp)" + Chr(13)
        SQL = SQL + " AND " + Chr(13)
    End If
    SQL = SQL + " Registro IN" + Chr(13)
    SQL = SQL + "           (" + Chr(13)
    SQL = SQL + "           SELECT Registro " + Chr(13)
    SQL = SQL + "           FROM EstContagem " + Chr(13)
    SQL = SQL + "           WHERE " + Chr(13)
    SQL = SQL + "           Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "           AND " + Chr(13)
    SQL = SQL + "           Registro BETWEEN  " + AspTip + TxtRegIni + AspTip + Chr(13) + " AND " + AspTip + TxtRegFim + AspTip + Chr(13)
    SQL = SQL + "           AND " + Chr(13)
    SQL = SQL + "           Data BETWEEN  " + MSqlDat(TxtDatIni) + " AND " + MSqlDat(TxtDatFim) + Chr(13)
    If ChkEfetivado.Value = 1 Then
        SQL = SQL + "           AND " + Chr(13)
        SQL = SQL + "           EfetivadoOk IS NOT NULL" + Chr(13)
    End If
    SQL = SQL + "            )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_EstContagemItemRel ON " + UsuarioOracle + ".EstContagemItemRel (Registro,Produto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando CadProdutoCustoRel ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadProdutoCustoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CadProdutoCustoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * FROM CadProdutoCusto " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " (Codigo,Data) IN" + Chr(13)
    SQL = SQL + "                    (SELECT Codigo,Max(Data) FROM CadProdutoCusto" + Chr(13)
    SQL = SQL + "                     WHERE" + Chr(13)
    SQL = SQL + "                     Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                     AND" + Chr(13)
    SQL = SQL + "                     Data < = " + MSqlDat(TxtDatFim) + Chr(13)
    SQL = SQL + "                     AND" + Chr(13)
    SQL = SQL + "                     Codigo IN (SELECT Produto FROM EstContaGemItemRel)" + Chr(13)
    SQL = SQL + "                     GROUP BY Codigo" + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CadProdutoCustoRel ON " + UsuarioOracle + ".CadProdutoCustoRel (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Titulo = Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 40)
    Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption + Titulo
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub TxtSuperior_GotFocus()
    TxtSuperior.SelStart = 0
    TxtSuperior.SelLength = Len(TxtSuperior)
End Sub
Private Sub TxtSuperior_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSuperior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "-" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtSuperior_LostFocus()
    MascTip = "99999#": MascCpo = TxtSuperior: Mascara: TxtSuperior = MascRet
End Sub
Private Sub TxtInferior_GotFocus()
    TxtInferior.SelStart = 0
    TxtInferior.SelLength = Len(TxtInferior)
End Sub
Private Sub TxtInferior_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInferior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: ListaEmpresa.SetFocus: Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "-" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtInferior_LostFocus()
    MascTip = "9999#": MascCpo = TxtInferior: Mascara: TxtInferior = MascRet
End Sub

Private Sub TxtEstoque_GotFocus()
    TxtEstoque.SelStart = 0
    TxtEstoque.SelLength = Len(TxtEstoque)
End Sub
Private Sub TxtEstoque_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEstoque_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: ListaEmpresa.SetFocus: Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "-" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtEstoque_LostFocus()
    MascTip = "999#": MascCpo = TxtEstoque: Mascara: TxtEstoque = MascRet
End Sub
'****************************************************************
Private Sub TxtRegIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtRegIni.SelStart = 0
    TxtRegIni.SelLength = Len(TxtRegIni)
    TxtRegIni.BackColor = &H80000016
End Sub
Private Sub TxtRegIni_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
       TxtRegIni = ""
       FocoPoint = True
       Set Foco = Me.TxtRegIni
       FrmGridCompraSoc.Show
   End If
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegIni_LostFocus()
    TxtRegIni.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtRegIni) <> 0 Then
        MascTip = "##########": MascCpo = TxtRegIni: Mascara: TxtRegIni = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    End If
End Sub
Private Sub TxtRegFim_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtRegFim.SelStart = 0
    TxtRegFim.SelLength = Len(TxtRegFim)
    TxtRegFim.BackColor = &H80000016
End Sub
Private Sub TxtRegFim_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
       TxtRegFim = ""
       FocoPoint = True
       Set Foco = Me.TxtRegFim
       FrmGridCompraSoc.Show
   End If
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegFim_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegFim_LostFocus()
    TxtRegFim.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtRegFim) <> 0 Then
        MascTip = "##########": MascCpo = TxtRegFim: Mascara: TxtRegFim = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    End If
End Sub
'****************************************************************
'****************************************************************
Private Sub TxtDatIni_GotFocus()
    TxtDatIni.SelStart = 0
    TxtDatIni.SelLength = Len(TxtDatIni)
    TxtDatIni.BackColor = &H80000016
End Sub
Private Sub TxtDatIni_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatIni_LostFocus()
    TxtDatIni.BackColor = &H80000005
    If Len(TxtDatIni) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDatIni: Mascara: TxtDatIni = MascRet
    End If
End Sub
Private Sub TxtDatFim_GotFocus()
    TxtDatFim.SelStart = 0
    TxtDatFim.SelLength = Len(TxtDatFim)
    TxtDatFim.BackColor = &H80000016
End Sub
Private Sub TxtDatFim_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatFim_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatFim_LostFocus()
    TxtDatFim.BackColor = &H80000005
    If Len(TxtDatFim) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDatFim: Mascara: TxtDatFim = MascRet
    End If
End Sub
Private Sub ChkFiltro_Click()
    If ChkFiltro.Value = 1 Then
       CmdFiltrar.Visible = True
       CmdImpOK.Enabled = False
    Else
       CmdFiltrar.Visible = False
       CmdImpOK.Enabled = True
    End If
End Sub
Private Sub ChkAtivo_Click()
    ListaGrupo.Clear
    ListaGrupoSelecionado.Clear
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    ListaEspecificacao.Clear
    ListaEspecificacaoSelecionado.Clear
    ListaSetor.Clear
    ListaSetorSelecionado.Clear
    ListaProduto.Clear
    ListaProdutoSelecionado.Clear
    CmdFiltrar.SetFocus
End Sub
Private Sub ChkEfetivado_Click()
    ListaGrupo.Clear
    ListaGrupoSelecionado.Clear
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    ListaEspecificacao.Clear
    ListaEspecificacaoSelecionado.Clear
    ListaSetor.Clear
    ListaSetorSelecionado.Clear
    ListaProduto.Clear
    ListaProdutoSelecionado.Clear
    CmdFiltrar.SetFocus
End Sub
Private Sub ChkLiberado_Click()
    ListaGrupo.Clear
    ListaGrupoSelecionado.Clear
    ListaClasse.Clear
    ListaClasseSelecionado.Clear
    ListaEspecificacao.Clear
    ListaEspecificacaoSelecionado.Clear
    ListaSetor.Clear
    ListaSetorSelecionado.Clear
    ListaProduto.Clear
    ListaProdutoSelecionado.Clear
    CmdFiltrar.SetFocus
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
