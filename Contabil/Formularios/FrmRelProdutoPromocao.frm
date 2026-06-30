VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmRelProdutoPromocao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatorio do Cadastro de Produtos  Promoção"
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
   Icon            =   "FrmRelProdutoPromocao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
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
      Begin VB.ListBox ListaDataSaida 
         BackColor       =   &H00E3FDFB&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   840
         Left            =   2400
         TabIndex        =   6
         Top             =   2730
         Width           =   2100
      End
      Begin VB.ListBox ListaDataEntrada 
         BackColor       =   &H00E3FDFB&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   840
         Left            =   150
         TabIndex        =   4
         Top             =   2700
         Width           =   2100
      End
      Begin VB.Frame Frame1 
         Height          =   500
         Left            =   100
         TabIndex        =   8
         Top             =   3930
         Width           =   4400
         Begin VB.OptionButton OptAtivo 
            Caption         =   "Entrando"
            Height          =   210
            Index           =   0
            Left            =   120
            TabIndex        =   9
            Top             =   180
            Width           =   1095
         End
         Begin VB.OptionButton OptAtivo 
            Caption         =   "Saindo"
            Height          =   210
            Index           =   1
            Left            =   1440
            TabIndex        =   10
            Top             =   180
            Width           =   1305
         End
         Begin VB.OptionButton OptAtivo 
            Caption         =   "Ativa"
            Height          =   210
            Index           =   2
            Left            =   3270
            TabIndex        =   11
            Top             =   180
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.Frame FraData 
         Height          =   540
         Left            =   100
         TabIndex        =   12
         Top             =   4320
         Width           =   4400
         Begin VB.TextBox TxtInicial 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   14
            Top             =   150
            Width           =   1100
         End
         Begin VB.TextBox TxtFinal 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   16
            Top             =   150
            Width           =   1100
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Height          =   210
            Left            =   120
            TabIndex        =   17
            Top             =   450
            Width           =   45
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Produtos :"
            Height          =   210
            Left            =   100
            TabIndex        =   13
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   15
            Top             =   180
            Width           =   120
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmRelProdutoPromocao.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmRelProdutoPromocao.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   46
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmRelProdutoPromocao.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   5880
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
         Height          =   2265
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   3995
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
            Height          =   1875
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   300
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4600
         TabIndex        =   19
         Top             =   180
         Width           =   6800
         _Version        =   65536
         _ExtentX        =   11994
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
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   1
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   21
            Top             =   465
            Width           =   2900
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   2630
            Picture         =   "FrmRelProdutoPromocao.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   24
            ToolTipText     =   "Filtrar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   2300
            Picture         =   "FrmRelProdutoPromocao.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   1970
            Picture         =   "FrmRelProdutoPromocao.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   22
            ToolTipText     =   "Classificar"
            Top             =   135
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   2
            Left            =   3000
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   26
            Top             =   465
            Width           =   3750
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmRelProdutoPromocao.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   27
            ToolTipText     =   "Classificar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmRelProdutoPromocao.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmRelProdutoPromocao.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   29
            ToolTipText     =   "Filtrar"
            Top             =   135
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   5
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   38
            Top             =   4665
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   51
            Left            =   5760
            Picture         =   "FrmRelProdutoPromocao.frx":4364
            Style           =   1  'Graphical
            TabIndex        =   39
            ToolTipText     =   "Classificar"
            Top             =   4335
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   6090
            Picture         =   "FrmRelProdutoPromocao.frx":4C2E
            Style           =   1  'Graphical
            TabIndex        =   40
            Top             =   4335
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   6405
            Picture         =   "FrmRelProdutoPromocao.frx":54F8
            Style           =   1  'Graphical
            TabIndex        =   41
            Top             =   4335
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   6400
            Picture         =   "FrmRelProdutoPromocao.frx":5DC2
            Style           =   1  'Graphical
            TabIndex        =   44
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   6075
            Picture         =   "FrmRelProdutoPromocao.frx":668C
            Style           =   1  'Graphical
            TabIndex        =   43
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   5750
            Picture         =   "FrmRelProdutoPromocao.frx":6F56
            Style           =   1  'Graphical
            TabIndex        =   42
            ToolTipText     =   "Classificar"
            Top             =   2920
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   4
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   36
            Top             =   3250
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6400
            Picture         =   "FrmRelProdutoPromocao.frx":7820
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6075
            Picture         =   "FrmRelProdutoPromocao.frx":80EA
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5750
            Picture         =   "FrmRelProdutoPromocao.frx":89B4
            Style           =   1  'Graphical
            TabIndex        =   32
            ToolTipText     =   "Classificar"
            Top             =   1520
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   3
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   31
            Top             =   1870
            Width           =   6690
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(1)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   1
            Left            =   60
            TabIndex        =   20
            Top             =   120
            Width           =   1900
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(2)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   2
            Left            =   3000
            TabIndex        =   25
            Top             =   120
            Width           =   2750
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(5)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   5
            Left            =   60
            TabIndex        =   37
            Top             =   4320
            Width           =   5700
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(4)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   4
            Left            =   50
            TabIndex        =   35
            Top             =   2910
            Width           =   5700
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmRelProdutoPromocao.frx":927E
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmRelProdutoPromocao.frx":9B48
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(3)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   320
            Index           =   3
            Left            =   60
            TabIndex        =   30
            Top             =   1510
            Width           =   5700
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
            Left            =   50
            TabIndex        =   45
            Top             =   5800
            Width           =   6700
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   225
         Left            =   90
         Top             =   4950
         Visible         =   0   'False
         Width           =   4410
         _ExtentX        =   7779
         _ExtentY        =   397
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
         Picture         =   "FrmRelProdutoPromocao.frx":A412
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label LblLista 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Saíndo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   6
         Left            =   2400
         TabIndex        =   5
         Top             =   2430
         Width           =   2100
      End
      Begin VB.Label LblLista 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Entrando"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   180
         TabIndex        =   3
         Top             =   2400
         Width           =   2100
      End
      Begin VB.Label LblBase 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DATA BASE : 01/01/2001"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   120
         TabIndex        =   7
         Top             =   3630
         Width           =   4395
      End
   End
End
Attribute VB_Name = "FrmRelProdutoPromocao"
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
Dim ListaClass(6) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(6) As Integer
Dim LstMax As Integer
Dim LstNom(6) As String
Dim LstTam(6) As Integer
Dim Titulo As String
Dim DataBase  As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LblBase.Caption = "DATA BASE : " + Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    DataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtInicial = PSqlMinTab("CadProduto", "Codigo")
    TxtFinal = PSqlMaxTab("CadProduto", "Codigo")
    '****************************************************************************************************************************
    ListaDataEntrada.Clear
    ListaDataSaida.Clear
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    CarregaDataBase
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '********************************************* PADROZINACAO *****************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":       LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Grupo":         LstTam(LstMax) = 5
    LstMax = LstMax + 1: LstNom(LstMax) = "Classe":        LstTam(LstMax) = 5
    LstMax = LstMax + 1: LstNom(LstMax) = "Especificacao": LstTam(LstMax) = 3
    LstMax = LstMax + 1: LstNom(LstMax) = "Setor":         LstTam(LstMax) = 2
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    LblData.Visible = False
    TxtData.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaDataBase()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT PromocaoInicio FROM CadProdutoPromocao" + Chr(13)
    SQL = SQL + " WHERE PromocaoInicio >= " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
    SQL = SQL + " GROUP BY PromocaoInicio" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            ListaDataEntrada.AddItem ("  " + Format(TblCons("PromocaoInicio"), "DD/MM/YYYY"))
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT PromocaoFinal FROM CadProdutoPromocao" + Chr(13)
    SQL = SQL + " WHERE PromocaoFinal >= " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
    SQL = SQL + " GROUP BY PromocaoFinal" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            ListaDataSaida.AddItem ("  " + Format(TblCons("PromocaoFinal"), "DD/MM/YYYY"))
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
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
Private Sub ListaDataEntrada_Click()
    LblBase.Caption = "DATA BASE : " + Trim(ListaDataEntrada.List(ListaDataEntrada.ListIndex))
    DataBase = Trim(ListaDataEntrada.List(ListaDataEntrada.ListIndex))
    OptAtivo(0).Value = True
End Sub
Private Sub ListaDataSaida_Click()
    LblBase.Caption = "DATA BASE : " + Trim(ListaDataSaida.List(ListaDataSaida.ListIndex))
    DataBase = Trim(ListaDataSaida.List(ListaDataSaida.ListIndex))
    OptAtivo(1).Value = True
End Sub
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("Notepad.Exe " + Arq, vbMaximizedFocus)
    OptAtivo(1).Value = True
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtInicial_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
    TxtInicial.BackColor = &H80000016
End Sub
Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtInicial = ""
        FocoPoint = True
        Set Foco = Me.TxtInicial
        FrmGridP.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}":  LimpaLista (0): Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInicial_LostFocus()
    TxtInicial.BackColor = &H80000005
    If TxtInicial <> "" Then
        LimpaLista (0)
        MascTip = "#####-#": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
        SQL = "SELECT Codigo FROM CadProduto "
        SQL = SQL + "WHERE Codigo = " + AspTip + TxtInicial + AspTip
        Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
        If TblCadProduto.EOF Then
            Set TblCadProduto = Nothing
            MsgBox "Não Cadastrado ...", vbInformation, "Atenção !!!"
            TxtInicial.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtFinal_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFinal.SelStart = 0
    TxtFinal.SelLength = Len(TxtFinal)
    TxtFinal.BackColor = &H80000016
End Sub
Private Sub TxtFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFinal = ""
        FocoPoint = True
        Set Foco = Me.TxtFinal
        FrmGridP.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}":  LimpaLista (0): Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFinal_LostFocus()
    TxtFinal.BackColor = &H80000005
    If TxtFinal <> "" Then
        LimpaLista (0)
        MascTip = "#####-#": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
        SQL = "SELECT Codigo FROM CadProduto "
        SQL = SQL + "WHERE Codigo = " + AspTip + TxtFinal + AspTip
        Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
        If TblCadProduto.EOF Then
            Set TblCadProduto = Nothing
            MsgBox "Não Cadastrado ...", vbInformation, "Atenção !!!"
            TxtFinal.SetFocus
            Exit Sub
        End If
    End If
End Sub
'*********************************************************************************************************************************
Private Sub OptAtivo_Click(Index As Integer)
    If Index = 2 Then
        LblBase.Caption = "DATA BASE : " + Format(TblWorkEmp("Data"), "DD/MM/YYYY")
        DataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    End If
    '****************************************************************************************************************************
    LimpaLista (0)
    CmdFiltro.SetFocus
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Menu\Menu.Vbp")) Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
            ListaRelatorio.SetFocus
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    For A = LstMax To 1 Step -1
        If Index = A Then Exit For
        Lista(A).Clear
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).Enabled = False
        CmdLista(A * 10 + 2).Enabled = False
        CmdLista(A * 10 + 3).Enabled = False
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).ToolTipText = "Classificar"
        CmdLista(A * 10 + 2).ToolTipText = "Todos"
        CmdLista(A * 10 + 3).ToolTipText = "Filtrar"
        '************************************************************************************************************************
        LblLista(A).BackColor = &H8000000F
    Next A
End Function
Private Sub Lista_DblClick(Index As Integer)
    LstIndex = Lista(Index).ListIndex
    If LstIndex < 0 Then Exit Sub
    LstTop = Lista(Index).TopIndex
    If Lista(Index).Selected(LstIndex) = True Then
        Lista(Index).Selected(LstIndex) = False
    Else
        Lista(Index).Selected(LstIndex) = True
    End If
    Lista(Index).TopIndex = LstTop
End Sub
Private Sub Lista_Click(Index As Integer)
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
End Sub
Private Sub Lista_ItemCheck(Index As Integer, Item As Integer)
    If CmdLista(Index * 10 + 2).ToolTipText = "" Then Exit Sub
    Dim Ok As Boolean
    Ok = False
    ListaClick = True
    For A = 0 To Lista(Index).ListCount - 1
        If Lista(Index).Selected(A) = True Then
            Ok = True
            Exit For
        End If
    Next A
    If Ok = True Then
        CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
    Else
        CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
    End If
    If CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture Then
        CmdLista(Index * 10 + 2).ToolTipText = "Todos"
        CmdLista(Index * 10 + 3).Enabled = False
    Else
        CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
        CmdLista(Index * 10 + 3).Enabled = True
    End If
    LimpaLista (Index)
End Sub
Private Sub CmdLista_Click(Indice As Integer)
    CmdIndex = Indice Mod 10
    Index = Indice \ 10
    LimpaLista (Index)
    If CmdIndex = 1 Then
        If ListaClass(Index) = False Then
            ListaClass(Index) = True
        Else
            ListaClass(Index) = False
        End If
        CarregaLista (Index)
        Exit Sub
    End If
    If CmdIndex = 2 Then
        Lista(Index).Visible = False
        DoEvents
        If InStr(UCase(CmdLista(Index * 10 + 2).ToolTipText), UCase("Todos")) <> 0 Then
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = True
            Next A
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
            CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
            CmdLista(Index * 10 + 3).Enabled = True
        Else
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = False
            Next A
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
            CmdLista(Index * 10 + 2).ToolTipText = "Todos"
            CmdLista(Index * 10 + 3).Enabled = False
        End If
        Lista(Index).Visible = True
        DoEvents
        Exit Sub
    End If
    If CmdIndex = 3 Then
        Dim Itens As Integer
        Itens = 0
        For A = 0 To Lista(Index).ListCount - 1
            If Lista(Index).Selected(A) = True Then
                Itens = Itens + 1
            End If
        Next A
        ListaItem(Index) = Itens
        '************************************************************************************************************************
        '************************************************************************************************************************
        CarregaLista (Index + 1)
    End If
End Sub
Function CarregaLista(ByVal Index As Integer)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = LstMax + 1 Then
        CmdImpOK.Enabled = True
        Exit Function
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 1 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " E.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " E.Fantasia AS Nome" + Chr(13)
        SQL = SQL + " FROM CadEmpresa E,CadProdutoPromocao V" + Chr(13)
        SQL = SQL + " WHERE E.Codigo = V.Empresa" + Chr(13)
        SQL = SQL + " AND   V.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        If OptAtivo(0).Value = True Then
            SQL = SQL + " AND   PromocaoInicio = " + MSqlDat(DataBase) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(1).Value = True Then
            SQL = SQL + " AND   PromocaoFinal = " + MSqlDat(CDate(DataBase)) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(2).Value = True Then
            SQL = SQL + " AND   (" + Chr(13)
            SQL = SQL + "          (" + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " >= V.PromocaoInicio" + Chr(13)
            SQL = SQL + "             AND " + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " <= V.PromocaoFinal" + Chr(13)
            SQL = SQL + "           )" + Chr(13)
            SQL = SQL + "        )" + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " E.Codigo," + Chr(13)
        SQL = SQL + " E.Fantasia"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " G.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " G.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadProduto P,CadProdutoGrupo G,CadProdutoPromocao V" + Chr(13)
        SQL = SQL + " WHERE P.Grupo = G.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Codigo = V.Codigo" + Chr(13)
        SQL = SQL + " AND   V.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        If OptAtivo(0).Value = True Then
            SQL = SQL + " AND   PromocaoInicio = " + MSqlDat(DataBase) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(1).Value = True Then
            SQL = SQL + " AND   PromocaoFinal = " + MSqlDat(CDate(DataBase)) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(2).Value = True Then
            SQL = SQL + " AND   (" + Chr(13)
            SQL = SQL + "          (" + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " >= V.PromocaoInicio" + Chr(13)
            SQL = SQL + "             AND " + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " <= V.PromocaoFinal" + Chr(13)
            SQL = SQL + "           )" + Chr(13)
            SQL = SQL + "        )" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "V.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " G.Codigo," + Chr(13)
        SQL = SQL + " G.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 3 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadProduto P,CadProdutoClasse C,CadProdutoPromocao V" + Chr(13)
        SQL = SQL + " WHERE P.Codigo = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Classe = C.Codigo" + Chr(13)
        SQL = SQL + " AND   V.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        If OptAtivo(0).Value = True Then
            SQL = SQL + " AND   PromocaoInicio = " + MSqlDat(DataBase) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(1).Value = True Then
            SQL = SQL + " AND   PromocaoFinal = " + MSqlDat(CDate(DataBase)) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(2).Value = True Then
            SQL = SQL + " AND   (" + Chr(13)
            SQL = SQL + "          (" + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " >= V.PromocaoInicio" + Chr(13)
            SQL = SQL + "             AND " + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " <= V.PromocaoFinal" + Chr(13)
            SQL = SQL + "           )" + Chr(13)
            SQL = SQL + "        )" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "L", True, "P.Grupo") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " C.Codigo," + Chr(13)
        SQL = SQL + " C.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 4 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " E.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " E.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadProduto P,CadProdutoEspecificacao E,CadProdutoPromocao V" + Chr(13)
        SQL = SQL + " WHERE P.Codigo = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Especificacao= E.Codigo" + Chr(13)
        SQL = SQL + " AND   V.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        If OptAtivo(0).Value = True Then
            SQL = SQL + " AND   PromocaoInicio = " + MSqlDat(DataBase) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(1).Value = True Then
            SQL = SQL + " AND   PromocaoFinal = " + MSqlDat(CDate(DataBase)) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(2).Value = True Then
            SQL = SQL + " AND   (" + Chr(13)
            SQL = SQL + "          (" + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " >= V.PromocaoInicio" + Chr(13)
            SQL = SQL + "             AND " + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " <= V.PromocaoFinal" + Chr(13)
            SQL = SQL + "           )" + Chr(13)
            SQL = SQL + "        )" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "L", True, "P.Grupo") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "L", True, "P.Classe") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " E.Codigo," + Chr(13)
        SQL = SQL + " E.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 5 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " S.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " S.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadProduto P,CadProdutoSetor S,CadProdutoPromocao V" + Chr(13)
        SQL = SQL + " WHERE P.Codigo = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Setor= S.Codigo" + Chr(13)
        SQL = SQL + " AND   V.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   V.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        If OptAtivo(0).Value = True Then
            SQL = SQL + " AND   PromocaoInicio = " + MSqlDat(DataBase) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(1).Value = True Then
            SQL = SQL + " AND   PromocaoFinal = " + MSqlDat(CDate(DataBase)) + Chr(13)
            SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
        End If
        If OptAtivo(2).Value = True Then
            SQL = SQL + " AND   (" + Chr(13)
            SQL = SQL + "          (" + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " >= V.PromocaoInicio" + Chr(13)
            SQL = SQL + "             AND " + Chr(13)
            SQL = SQL + "             " + MSqlDat(DataBase) + " <= V.PromocaoFinal" + Chr(13)
            SQL = SQL + "           )" + Chr(13)
            SQL = SQL + "        )" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "V.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "L", True, "P.Grupo") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "L", True, "P.Classe") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "L", True, "P.Especificacao") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " S.Codigo," + Chr(13)
        SQL = SQL + " S.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '****************************************************************************************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Function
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
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Max = 15
    Termometro.Visible = True
    '****************************************************************************************************************************
    Me.Caption = "SELECIONANDO ARQUIVOS ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadProdutoPromocaoRel"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 1
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 2
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " DataBase      DATE        ," + Chr(13)
    SQL = SQL + " Observacao    VARCHAR2(30)," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 3
    '****************************************************************************************************************************
    For A = 1 To LstMax
        '************************************************************************************************************************
        SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
        SQL = SQL + " (Empresa,DataBase,Observacao,Filtro)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(DataBase) + "," + Chr(13)
        If OptAtivo(0).Value = True Then SQL = SQL + " " + AspTip + UCase(OptAtivo(0).Caption) + AspTip + "," + Chr(13)
        If OptAtivo(1).Value = True Then SQL = SQL + " " + AspTip + UCase(OptAtivo(1).Caption) + AspTip + "," + Chr(13)
        If OptAtivo(2).Value = True Then SQL = SQL + " " + AspTip + UCase(OptAtivo(2).Caption) + AspTip + "," + Chr(13)
        SQL = SQL + " " + AspTip + Left(LstNom(A) + ":" + PLstSel("T", Lista(A), LstTam(A), "R", True, "Texto"), 2048) + AspTip + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    Termometro.Value = 5
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CadProdutoPromocaoRel" + Chr(13)
    SQL = SQL + " AS SELECT V.* FROM CadProduto P,CadProdutoPromocao V" + Chr(13)
    SQL = SQL + " WHERE P.Codigo = V.Codigo" + Chr(13)
    If OptAtivo(0).Value = True Then
       SQL = SQL + " AND   PromocaoInicio = " + MSqlDat(DataBase) + Chr(13)
       SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
       SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
    End If
    If OptAtivo(1).Value = True Then
       SQL = SQL + " AND   PromocaoFinal = " + MSqlDat(CDate(DataBase)) + Chr(13)
       SQL = SQL + " AND   V.Promocao IS NOT NULL" + Chr(13)
       SQL = SQL + " AND   V.Promocao > 0" + Chr(13)
    End If
    If OptAtivo(2).Value = True Then
       SQL = SQL + " AND   (" + Chr(13)
       SQL = SQL + "          (" + Chr(13)
       SQL = SQL + "             " + MSqlDat(DataBase) + " >= V.PromocaoInicio" + Chr(13)
       SQL = SQL + "             AND " + Chr(13)
       SQL = SQL + "             " + MSqlDat(DataBase) + " <= V.PromocaoFinal" + Chr(13)
       SQL = SQL + "           )" + Chr(13)
       SQL = SQL + "        )" + Chr(13)
    End If
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "V.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "L", True, "P.Grupo") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "L", True, "P.Classe") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "L", True, "P.Especificacao") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "L", True, "P.Setor") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 8
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Codigo ON " + UsuarioOracle + ".CadProdutoPromocaoRel (Codigo,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 9
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Empresa ON " + UsuarioOracle + ".CadProdutoPromocaoRel (Empresa,Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 10
    '****************************************************************************************************************************
    Me.Caption = "ANALISANDO CUSTOS ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadProdutoCustoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CadProdutoCustoRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * FROM CadProdutoCusto " + Chr(13)
    SQL = SQL + PLstSel("W", Lista(1), LstTam(1), "L", True, "Empresa") + Chr(13)
    SQL = SQL + " AND Codigo IN (SELECT Codigo FROM " + UsuarioOracle + ".CadProdutoPromocaoRel)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " (Codigo,Data) IN" + Chr(13)
    SQL = SQL + "                (" + Chr(13)
    SQL = SQL + "                 SELECT Codigo,Max(Data)" + Chr(13)
    SQL = SQL + "                 FROM CadProdutoCusto " + Chr(13)
    SQL = SQL + "                 "
    SQL = SQL + PLstSel("W", Lista(1), LstTam(1), "L", True, "Empresa") + Chr(13)
    SQL = SQL + "                 AND " + Chr(13)
    SQL = SQL + "                 Codigo IN (SELECT Codigo FROM " + UsuarioOracle + ".CadProdutoPromocaoRel)" + Chr(13)
    SQL = SQL + "                 GROUP BY Codigo" + Chr(13)
    SQL = SQL + "                 )"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 13
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_CadProdutoCustoRel ON " + UsuarioOracle + ".CadProdutoCustoRel (Produto,Data) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = 15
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
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

