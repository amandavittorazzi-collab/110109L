VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmRelCadProduto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatorio do Cadastro de Produtos"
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
   Icon            =   "FrmRelCadProduto.frx":0000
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
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   100
         Top             =   4890
         Visible         =   0   'False
         Width           =   4395
         _ExtentX        =   7752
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
         Picture         =   "FrmRelCadProduto.frx":030A
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Frame Frame1 
         Height          =   400
         Left            =   100
         TabIndex        =   3
         Top             =   2450
         Width           =   4400
         Begin VB.OptionButton OptAtivo 
            Caption         =   "Ativo"
            Height          =   210
            Index           =   0
            Left            =   120
            TabIndex        =   4
            Top             =   150
            Width           =   1095
         End
         Begin VB.OptionButton OptAtivo 
            Caption         =   "Inativo"
            Height          =   210
            Index           =   1
            Left            =   1440
            TabIndex        =   5
            Top             =   150
            Width           =   1305
         End
         Begin VB.OptionButton OptAtivo 
            Caption         =   "Geral"
            Height          =   210
            Index           =   2
            Left            =   3270
            TabIndex        =   6
            Top             =   150
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.Frame Frame2 
         Height          =   870
         Left            =   100
         TabIndex        =   7
         Top             =   2850
         Width           =   4400
         Begin VB.OptionButton OptQtd 
            Caption         =   "Positivos"
            Height          =   210
            Index           =   0
            Left            =   400
            TabIndex        =   8
            Top             =   170
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton OptQtd 
            Caption         =   "Zerados"
            Height          =   210
            Index           =   1
            Left            =   400
            TabIndex        =   9
            Top             =   380
            Width           =   1095
         End
         Begin VB.OptionButton OptQtd 
            Caption         =   "Zerados e Negativos"
            Height          =   210
            Index           =   3
            Left            =   2100
            TabIndex        =   11
            Top             =   170
            Width           =   1995
         End
         Begin VB.OptionButton OptQtd 
            Caption         =   "Zerados e Positivos"
            Height          =   210
            Index           =   4
            Left            =   2100
            TabIndex        =   12
            Top             =   380
            Width           =   1995
         End
         Begin VB.OptionButton OptQtd 
            Caption         =   "Negativos"
            Height          =   210
            Index           =   2
            Left            =   400
            TabIndex        =   10
            Top             =   590
            Width           =   1095
         End
         Begin VB.OptionButton OptQtd 
            Caption         =   "Geral"
            Height          =   210
            Index           =   5
            Left            =   2100
            TabIndex        =   13
            Top             =   590
            Width           =   1095
         End
      End
      Begin VB.Frame FraData 
         Height          =   1150
         Left            =   100
         TabIndex        =   14
         Top             =   3700
         Width           =   4400
         Begin VB.TextBox TxtAltMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   24
            Top             =   800
            Width           =   1100
         End
         Begin VB.TextBox TxtAltMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   26
            Top             =   800
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   20
            Top             =   450
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   22
            Top             =   450
            Width           =   1100
         End
         Begin VB.TextBox TxtInicial 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   16
            Top             =   150
            Width           =   1100
         End
         Begin VB.TextBox TxtFinal 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   18
            Top             =   150
            Width           =   1100
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Ult.Alteração.:"
            Height          =   210
            Left            =   105
            TabIndex        =   23
            Top             =   795
            Width           =   1020
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   25
            Top             =   800
            Width           =   105
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Cadastro :"
            Height          =   210
            Left            =   105
            TabIndex        =   19
            Top             =   450
            Width           =   750
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   21
            Top             =   450
            Width           =   105
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Produtos :"
            Height          =   210
            Left            =   100
            TabIndex        =   15
            Top             =   150
            Width           =   735
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   17
            Top             =   150
            Width           =   120
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmRelCadProduto.frx":0326
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmRelCadProduto.frx":08B0
         Style           =   1  'Graphical
         TabIndex        =   55
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmRelCadProduto.frx":0BBA
         Style           =   1  'Graphical
         TabIndex        =   56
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
         Height          =   2300
         Left            =   100
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   4057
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
         TabIndex        =   28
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
            TabIndex        =   30
            Top             =   465
            Width           =   2900
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   2630
            Picture         =   "FrmRelCadProduto.frx":0EC4
            Style           =   1  'Graphical
            TabIndex        =   33
            ToolTipText     =   "Filtrar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   2300
            Picture         =   "FrmRelCadProduto.frx":178E
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   1970
            Picture         =   "FrmRelCadProduto.frx":2058
            Style           =   1  'Graphical
            TabIndex        =   31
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
            TabIndex        =   35
            Top             =   465
            Width           =   3750
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmRelCadProduto.frx":2922
            Style           =   1  'Graphical
            TabIndex        =   36
            ToolTipText     =   "Classificar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmRelCadProduto.frx":31EC
            Style           =   1  'Graphical
            TabIndex        =   37
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmRelCadProduto.frx":3AB6
            Style           =   1  'Graphical
            TabIndex        =   38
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
            TabIndex        =   47
            Top             =   4665
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   51
            Left            =   5760
            Picture         =   "FrmRelCadProduto.frx":4380
            Style           =   1  'Graphical
            TabIndex        =   48
            ToolTipText     =   "Classificar"
            Top             =   4335
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   6090
            Picture         =   "FrmRelCadProduto.frx":4C4A
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   4335
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   6405
            Picture         =   "FrmRelCadProduto.frx":5514
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   4335
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   6400
            Picture         =   "FrmRelCadProduto.frx":5DDE
            Style           =   1  'Graphical
            TabIndex        =   53
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   6075
            Picture         =   "FrmRelCadProduto.frx":66A8
            Style           =   1  'Graphical
            TabIndex        =   52
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   5750
            Picture         =   "FrmRelCadProduto.frx":6F72
            Style           =   1  'Graphical
            TabIndex        =   51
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
            TabIndex        =   45
            Top             =   3250
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6400
            Picture         =   "FrmRelCadProduto.frx":783C
            Style           =   1  'Graphical
            TabIndex        =   43
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6075
            Picture         =   "FrmRelCadProduto.frx":8106
            Style           =   1  'Graphical
            TabIndex        =   42
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5750
            Picture         =   "FrmRelCadProduto.frx":89D0
            Style           =   1  'Graphical
            TabIndex        =   41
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
            TabIndex        =   40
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
            TabIndex        =   29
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
            TabIndex        =   34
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
            TabIndex        =   46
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
            TabIndex        =   44
            Top             =   2910
            Width           =   5700
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmRelCadProduto.frx":929A
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmRelCadProduto.frx":9B64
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
            TabIndex        =   39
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
            TabIndex        =   54
            Top             =   5800
            Width           =   6700
         End
      End
   End
End
Attribute VB_Name = "FrmRelCadProduto"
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
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtInicial = PSqlMinTab("CadProduto", "Codigo")
    TxtFinal = PSqlMaxTab("CadProduto", "Codigo")
    '****************************************************************************************************************************
    TxtDataMin = PSqlMinTab("CadProduto", "Cadastro")
    TxtDataMax = PSqlMaxTab("CadProduto", "Cadastro")
    '****************************************************************************************************************************
    TxtAltMin = PSqlMinTab("CadProduto", "UltimaAlteracao")
    TxtAltMax = PSqlMaxTab("CadProduto", "UltimaAlteracao")
    '****************************************************************************************************************************
    Me.Show
    DoEvents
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
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("Notepad.Exe " + Arq, vbMaximizedFocus)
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInicial_LostFocus()
    TxtInicial.BackColor = &H80000005
    If TxtInicial <> "" Then
        LimpaLista (0)
        MascTip = "#####-#": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
        SQL = " SELECT Codigo FROM CadProduto "
        SQL = SQL + " WHERE Codigo = " + AspTip + TxtInicial + AspTip
        Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
        If TblCadProduto.EOF Then
            Set TblCadProduto = Nothing
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFinal_LostFocus()
    TxtFinal.BackColor = &H80000005
    If TxtFinal <> "" Then
        LimpaLista (0)
        MascTip = "#####-#": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
        SQL = " SELECT Codigo FROM CadProduto "
        SQL = SQL + " WHERE Codigo = " + AspTip + TxtFinal + AspTip
        Set TblCadProduto = AbreTabela.SqlSELECT(SQL)
        If TblCadProduto.EOF Then
            Set TblCadProduto = Nothing
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtFinal.SetFocus
            Exit Sub
        End If
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    TxtDataMin.BackColor = &H80000005
    If Len(TxtDataMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
        LimpaLista (0)
    End If
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    TxtDataMax.BackColor = &H80000005
    If Len(TxtDataMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtAltMin_GotFocus()
    TxtAltMin.SelStart = 0
    TxtAltMin.SelLength = Len(TxtAltMin)
    TxtAltMin.BackColor = &H80000016
End Sub
Private Sub TxtAltMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAltMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtAltMin_LostFocus()
    TxtAltMin.BackColor = &H80000005
    If Len(TxtAltMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtAltMin: Mascara: TxtAltMin = MascRet
        LimpaLista (0)
    End If
End Sub
Private Sub TxtAltMax_GotFocus()
    TxtAltMax.SelStart = 0
    TxtAltMax.SelLength = Len(TxtAltMax)
    TxtAltMax.BackColor = &H80000016
End Sub
Private Sub TxtAltMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAltMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtAltMax_LostFocus()
    TxtAltMax.BackColor = &H80000005
    If Len(TxtAltMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtAltMax: Mascara: TxtAltMax = MascRet
        LimpaLista (0)
    End If
End Sub

Private Sub OptAtivo_Click(Index As Integer)
    LimpaLista (0)
    CmdFiltro.SetFocus
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Menu\Menu.vbp")) Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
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
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " E.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " E.Fantasia AS Nome" + Chr(13)
        SQL = SQL + " FROM CadEmpresa E" + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    If Index = 2 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " G.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " G.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadProduto P,CadProdutoGrupo G" + Chr(13)
        SQL = SQL + " WHERE P.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   P.Cadastro BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   P.UltimaAlteracao BETWEEN " + MSqlDat(TxtAltMin) + " AND " + MSqlDat(TxtAltMax) + Chr(13)
        SQL = SQL + " AND   P.Grupo = G.Codigo" + Chr(13)
        If OptAtivo(0).Value = True Then
            SQL = SQL + " AND   P.Ativo IS NOT NULL" + Chr(13)
        End If
        If OptAtivo(1).Value = True Then
            SQL = SQL + " AND   P.Ativo IS NULL" + Chr(13)
        End If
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 3 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " C.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " C.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadProduto P,CadProdutoClasse C" + Chr(13)
        SQL = SQL + " WHERE P.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   P.Cadastro BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   P.UltimaAlteracao BETWEEN " + MSqlDat(TxtAltMin) + " AND " + MSqlDat(TxtAltMax) + Chr(13)
        SQL = SQL + " AND   P.Classe = C.Codigo" + Chr(13)
        If OptAtivo(0).Value = True Then
            SQL = SQL + " AND   P.Ativo IS NOT NULL" + Chr(13)
        End If
        If OptAtivo(1).Value = True Then
            SQL = SQL + " AND   P.Ativo IS NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Grupo") + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 4 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " E.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " E.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadProduto P,CadProdutoEspecificacao E" + Chr(13)
        SQL = SQL + " WHERE P.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   P.Cadastro BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   P.UltimaAlteracao BETWEEN " + MSqlDat(TxtAltMin) + " AND " + MSqlDat(TxtAltMax) + Chr(13)
        SQL = SQL + " AND   P.Especificacao= E.Codigo" + Chr(13)
        If OptAtivo(0).Value = True Then
            SQL = SQL + " AND   P.Ativo IS NOT NULL" + Chr(13)
        End If
        If OptAtivo(1).Value = True Then
            SQL = SQL + " AND   P.Ativo IS NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Grupo") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Classe") + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 5 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " S.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " S.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadProduto P,CadProdutoSetor S" + Chr(13)
        SQL = SQL + " WHERE P.Codigo BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   P.Cadastro BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   P.UltimaAlteracao BETWEEN " + MSqlDat(TxtAltMin) + " AND " + MSqlDat(TxtAltMax) + Chr(13)
        SQL = SQL + " AND   P.Setor= S.Codigo" + Chr(13)
        If OptAtivo(0).Value = True Then
            SQL = SQL + " AND   P.Ativo IS NOT NULL" + Chr(13)
        End If
        If OptAtivo(1).Value = True Then
            SQL = SQL + " AND   P.Ativo IS NULL" + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Grupo") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Classe") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "P.Especificacao") + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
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
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadProdutoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " DataBase      DATE        ," + Chr(13)
    SQL = SQL + " Observacao    VARCHAR2(30)," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To LstMax
        '************************************************************************************************************************
        SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
        SQL = SQL + " (Empresa,DataBase,Observacao,Filtro)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        If OptQtd(0).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(0).Caption) + AspTip + "," + Chr(13)
        If OptQtd(1).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(1).Caption) + AspTip + "," + Chr(13)
        If OptQtd(2).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(2).Caption) + AspTip + "," + Chr(13)
        If OptQtd(3).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(3).Caption) + AspTip + "," + Chr(13)
        If OptQtd(4).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(4).Caption) + AspTip + "," + Chr(13)
        If OptQtd(5).Value = True Then SQL = SQL + " " + AspTip + UCase(OptQtd(5).Caption) + AspTip + "," + Chr(13)
        SQL = SQL + " " + AspTip + Left(LstNom(A) + ":" + PLstSel("T", Lista(A), LstTam(A), "R", True), 2048) + AspTip + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CadProdutoRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Codigo                  VARCHAR2(7)  ," + Chr(13)
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " Ativo                   VARCHAR2(1)  ," + Chr(13)
    SQL = SQL + " Quantidade              NUMBER(12,3) DEFAULT " + MSqlStr("0") + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Codigo ON " + UsuarioOracle + ".CadProdutoRel (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Empresa ON " + UsuarioOracle + ".CadProdutoRel (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Max = Lista(1).ListCount - 1
    Termometro.Visible = True
    '****************************************************************************************************************************
    For Emp = 0 To Lista(1).ListCount - 1
        If Lista(1).Selected(Emp) = True Then
            Empresa = Right(Lista(1).List(Emp), 2)
            '********************************************************************************************************************
            SQL = " INSERT INTO " + UsuarioOracle + ".CadProdutoRel" + Chr(13)
            SQL = SQL + " NOLOGGING"
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + "  /*+ APPEND */ " + Chr(13)
            SQL = SQL + " E.Codigo ," + MSqlStr(Empresa) + " ,P.Ativo,E.Empresa" + Empresa + Chr(13)
            SQL = SQL + " FROM CadProduto P,CadProdutoEstoque E" + Chr(13)
            SQL = SQL + " WHERE P.Codigo = E.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Cadastro BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
            SQL = SQL + " AND   P.UltimaAlteracao BETWEEN " + MSqlDat(TxtAltMin) + " AND " + MSqlDat(TxtAltMax) + Chr(13)
            If OptAtivo(0).Value = True Then
                SQL = SQL + " AND   P.Ativo IS NOT NULL" + Chr(13)
            End If
            If OptAtivo(1).Value = True Then
                SQL = SQL + " AND   P.Ativo IS NULL" + Chr(13)
            End If
            SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Grupo") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Classe") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "P.Especificacao") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "P.Setor") + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    Next Emp
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldos ..."
    '****************************************************************************************************************************
    If OptQtd(0).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoRel WHERE Quantidade <= " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptQtd(1).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoRel WHERE Quantidade <> " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptQtd(2).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoRel WHERE Quantidade >= " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptQtd(3).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoRel WHERE Quantidade >  " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptQtd(4).Value = True Then
        SQL = " DELETE  " + UsuarioOracle + ".CadProdutoRel WHERE Quantidade <  " + MSqlStr("0") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";PWD=" + SenhaOracle + ";DSN=" + ServicoOracle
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
