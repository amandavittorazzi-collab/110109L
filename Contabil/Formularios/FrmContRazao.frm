VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUPROGRESS.OCX"
Begin VB.Form FrmContRazao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Razões Contábeis"
   ClientHeight    =   6450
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
   Icon            =   "FrmContRazao.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6450
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6400
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12000
      _Version        =   65536
      _ExtentX        =   21167
      _ExtentY        =   11289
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
      Begin VB.CommandButton CmdRazaoCCusto 
         Caption         =   "Razões por Centro de Custo"
         Height          =   600
         Left            =   100
         TabIndex        =   34
         Top             =   3900
         Width           =   4380
      End
      Begin VB.Frame FraData 
         BorderStyle     =   0  'None
         Height          =   360
         Left            =   600
         TabIndex        =   36
         Top             =   1850
         Width           =   3360
         Begin VB.TextBox TxtDataFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2250
            MaxLength       =   10
            TabIndex        =   38
            Top             =   0
            Width           =   1100
         End
         Begin VB.TextBox TxtDataIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   780
            MaxLength       =   10
            TabIndex        =   37
            Top             =   0
            Width           =   1100
         End
         Begin VB.Label LblDataA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   1980
            TabIndex        =   40
            Top             =   0
            Width           =   120
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo :"
            Height          =   210
            Left            =   0
            TabIndex        =   39
            Top             =   0
            Width           =   630
         End
      End
      Begin VB.CommandButton CmdRazaoAnt 
         Caption         =   "Razões Antigos"
         Height          =   600
         Left            =   100
         TabIndex        =   35
         Top             =   4560
         Visible         =   0   'False
         Width           =   4380
      End
      Begin VB.CheckBox ChkAnual 
         Caption         =   "Anual : 01/01/2011 a 31/01/2011"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   255
         Left            =   780
         TabIndex        =   33
         Top             =   2200
         Width           =   2925
      End
      Begin VB.Frame Frame1 
         Height          =   1245
         Left            =   90
         TabIndex        =   3
         Top             =   2600
         Width           =   4380
         Begin VB.OptionButton OptMov 
            Caption         =   "Todas as Contas do Plano de Contas"
            Height          =   285
            Index           =   2
            Left            =   500
            TabIndex        =   6
            Top             =   780
            Width           =   3255
         End
         Begin VB.OptionButton OptMov 
            Caption         =   "Contas com Movimento e com Saldos"
            Height          =   285
            Index           =   1
            Left            =   500
            TabIndex        =   5
            Top             =   480
            Width           =   3255
         End
         Begin VB.OptionButton OptMov 
            Caption         =   "Somente Contas com Movimento"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   285
            Index           =   0
            Left            =   500
            TabIndex        =   4
            Top             =   180
            Value           =   -1  'True
            Width           =   3255
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmContRazao.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmContRazao.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   5880
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2680
         Picture         =   "FrmContRazao.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   32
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
         Height          =   1580
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4380
         _Version        =   65536
         _ExtentX        =   7726
         _ExtentY        =   2787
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
         Begin VB.CheckBox ChkConta 
            Caption         =   "Filtrar apenas Conta - Sem CC,Lote,Sigla"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C000C0&
            Height          =   285
            Left            =   330
            TabIndex        =   41
            Top             =   1250
            Width           =   3840
         End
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
            Height          =   885
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4600
         TabIndex        =   8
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
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   255
            Left            =   60
            Top             =   5820
            Visible         =   0   'False
            Width           =   6675
            _ExtentX        =   11774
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
            Picture         =   "FrmContRazao.frx":0EA8
            FillStyle       =   1
            Value           =   50
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   1
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   10
            Top             =   480
            Width           =   3350
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   2
            Left            =   3400
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   15
            Top             =   480
            Width           =   3350
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   3
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   20
            Top             =   1870
            Width           =   6700
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   2460
            Index           =   4
            Left            =   60
            Style           =   1  'Checkbox
            TabIndex        =   22
            Top             =   3285
            Width           =   6700
         End
         Begin VB.CommandButton CmdLista 
            Height          =   285
            Index           =   40
            Left            =   5400
            Picture         =   "FrmContRazao.frx":0EC4
            Style           =   1  'Graphical
            TabIndex        =   23
            ToolTipText     =   "Filtrar"
            Top             =   2970
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   6390
            Picture         =   "FrmContRazao.frx":100E
            Style           =   1  'Graphical
            TabIndex        =   26
            Top             =   2970
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   6060
            Picture         =   "FrmContRazao.frx":18D8
            Style           =   1  'Graphical
            TabIndex        =   25
            Top             =   2970
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   5730
            Picture         =   "FrmContRazao.frx":21A2
            Style           =   1  'Graphical
            TabIndex        =   24
            ToolTipText     =   "Classificar"
            Top             =   2970
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmContRazao.frx":2A6C
            Style           =   1  'Graphical
            TabIndex        =   18
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmContRazao.frx":3336
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmContRazao.frx":3C00
            Style           =   1  'Graphical
            TabIndex        =   16
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5750
            Picture         =   "FrmContRazao.frx":44CA
            Style           =   1  'Graphical
            TabIndex        =   27
            ToolTipText     =   "Classificar"
            Top             =   1550
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6075
            Picture         =   "FrmContRazao.frx":4D94
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   1550
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6400
            Picture         =   "FrmContRazao.frx":565E
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   1550
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   2390
            Picture         =   "FrmContRazao.frx":5F28
            Style           =   1  'Graphical
            TabIndex        =   11
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   2720
            Picture         =   "FrmContRazao.frx":67F2
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   3050
            Picture         =   "FrmContRazao.frx":70BC
            Style           =   1  'Graphical
            TabIndex        =   13
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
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
            Left            =   30
            TabIndex        =   21
            Top             =   2985
            Width           =   5335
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
            Height          =   320
            Index           =   2
            Left            =   3400
            TabIndex        =   14
            Top             =   140
            Width           =   2300
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmContRazao.frx":7986
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmContRazao.frx":8250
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
            Height          =   315
            Index           =   3
            Left            =   45
            TabIndex        =   19
            Top             =   1560
            Width           =   5655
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
            Height          =   320
            Index           =   1
            Left            =   50
            TabIndex        =   9
            Top             =   140
            Width           =   2300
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
            TabIndex        =   30
            Top             =   5800
            Width           =   6700
         End
      End
   End
End
Attribute VB_Name = "FrmContRazao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************************************************************
Dim A
'****************************************************************************************************************************
Dim ListaItem(6) As Integer
Dim ListaClick As Boolean
Dim ListaClass(6) As Boolean
Dim LstNom(6) As String
Dim LstTam(6) As Integer
Dim LstMax As Integer
Dim LstClick As Boolean
Dim Titulo As String
'****************************************************************************************************************************
Dim DatIni As String
Dim DatFim As String
'****************************************************************************************************************************
Dim FiltroDiario As Boolean
Dim TotalDiario As Boolean
'****************************************************************************************************************************
Dim PerHeight As Double
Dim PerWidth As Double
'****************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "CCusto":         LstTam(LstMax) = 5        '1
    LstMax = LstMax + 1: LstNom(LstMax) = "Lote":           LstTam(LstMax) = 6        '2
    LstMax = LstMax + 1: LstNom(LstMax) = "Sigla":          LstTam(LstMax) = 3        '3
    LstMax = LstMax + 1: LstNom(LstMax) = "Classificacao":  LstTam(LstMax) = 13       '4
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + (LstNom(A)))
    Next A
    '****************************************************************************************************************************
    LblLista(1).Caption = UCase("C.Custo")
    LblLista(2).Caption = UCase("Lote")
    LblLista(4).Caption = UCase("Classificacao")
    '****************************************************************************************************************************
    ChkAnual.Caption = "Anual : 01/01/" + Format(TblWorkEmp("Data"), "YYYY") + " a " + MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    DatIni = MDataPri(TblWorkEmp("Data"))
    DatFim = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    If (UCase(CaminhoSistemaTerceiros) = UCase("Luzitana")) Or (UCase(CaminhoSistemaTerceiros) = UCase("Montez")) Then
        CmdRazaoAnt.Visible = True
    End If
    '****************************************************************************************************************************
    PerHeight = 1
    PerWidth = 1
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
'    FiltroDiario = False
    TotalDiario = True
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    SQL = "SELECT TipoRazao FROM ContContador WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ChkConta.Value = MVal(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ChkConta_Click()
    SQL = "UPDATE ContContador SET TipoRazao = " + MSqlStr(ChkConta.Value) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
   '****************************************************************************************************************************
End Sub
Private Sub Relatorios()
    '****************************************************************************************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, MLeftSt("Titulo                                  ", 40) + "NomedoRpt"
    Print #1, MLeftSt("1-Razao Saldos Diários                  ", 40) + "ContRazaoConta.rpt"
    Print #1, MLeftSt("2-Razao Analitico                       ", 40) + "ContRazaoAnalitico.rpt"
    Print #1, MLeftSt("3-Razao Conta Débito Crédito            ", 40) + "ContRazaoContaDCS.rpt"
   'Print #1, MLeftSt("1-Razao Saldos Diários-Coluna D/C       ", 40) + "ContRazaoContaDC.rpt"
   'Print #1, MLeftSt("3-Razao Analitico Diario                ", 40) + "ContRazaoAnaliticoDiario.rpt"
   'Print #1, MLeftSt("4-Consistência por Lote                 ", 40) + "ContRazaoAnaliticoLote.rpt"
   'Print #1, MLeftSt("9-Razao Saldos Diários-Filtro Data      ", 40) + "ContRazaoContaData.rpt"
    Close #1
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        Nome = Trim(Left(WW, 40))
        Rpt = UCase(Trim(Mid(WW, 41)))
        Rpt = Replace(Rpt, UCase(".Rpt"), "")
        If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
            ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
        End If
    Wend
    Close #1
End Sub
'********************************************************************************************************************************
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 500))
    CmdImpOK.Enabled = False
    If InStr(UCase(ListaRelatorio.List(ListaRelatorio.ListIndex)), UCase("ContRazaoContaData")) <> 0 Or InStr(UCase(ListaRelatorio.List(ListaRelatorio.ListIndex)), UCase("ContRazaoConta")) <> 0 Then
        ChkAnual.Visible = False
        TotalDiario = True
        FraData.Visible = True
        TxtDataIni = MDataPri(TblWorkEmp("Data"))
        TxtDataFin = MDataUlt(TblWorkEmp("Data"))
        '****************************************************************************************************************************
        DatIni = MDataPri(TxtDataIni)
        DatFim = MDataUlt(TxtDataFin)
        '****************************************************************************************************************************
        FiltroDiario = True
        '****************************************************************************************************************************
        TxtDataIni.SetFocus
    Else
        ChkAnual.Visible = True
        TotalDiario = False
        FraData.Visible = False
        '****************************************************************************************************************************
        DatIni = MDataPri(TblWorkEmp("Data"))
        DatFim = MDataUlt(TblWorkEmp("Data"))
        '****************************************************************************************************************************
        FiltroDiario = False
        '****************************************************************************************************************************
    End If
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
Private Sub ChkAnual_Click()
   If ChkAnual.Value = 1 Then
      DatIni = "01/01/" + Format(TblWorkEmp("Data"), "YYYY")
   Else
      DatIni = MDataPri(TblWorkEmp("Data"))
   End If
   If PLstCount(Lista(1)) > 0 Then CmdFiltro_Click
End Sub
'*********************************************************************************************************************************
'************************************************** Seleção **********************************************************************
'*********************************************************************************************************************************
Private Sub OptMov_Click(Index As Integer)
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
   '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Filtrar **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
   '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    '*********************************************************************************************************************************
    For A = 4 To 1 Step -1
       If Index = A Then Exit For
       Lista(A).Clear
       '*********************************************************************************************************************************
       If A = 4 Then
          CmdLista(A * 10 + 0).Enabled = False
       End If
       CmdLista(A * 10 + 1).Enabled = False
       CmdLista(A * 10 + 2).Enabled = False: CmdLista(A * 10 + 2).Picture = ImgLista(0).Picture
       CmdLista(A * 10 + 3).Enabled = False
       '*********************************************************************************************************************************
       CmdLista(A * 10 + 1).ToolTipText = "Classificar"
       CmdLista(A * 10 + 2).ToolTipText = "Todos"
       CmdLista(A * 10 + 3).ToolTipText = "Filtrar"
       '*********************************************************************************************************************************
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
    If LstClick = True Then Exit Sub
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 500))
    For A = Index + 1 To LstMax
        Lista(A).Clear
        LblLista(A).BackColor = &H8000000F
        CmdLista(A * 10 + 1).Enabled = False
        CmdLista(A * 10 + 2).Enabled = False
        CmdLista(A * 10 + 3).Enabled = False
    Next A
    CmdImpOK.Enabled = False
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
End Sub
Private Sub CmdLista_Click(Indice As Integer)
    CmdIndex = Indice Mod 10
    Index = Indice \ 10
    LimpaLista (Index)
    If CmdIndex = 0 Then
        Palavra = UCase(InputBox("Digite palavra completa ou abreviada" + vbCrLf + "com virgula ou ponto e virgula em qualquer ordem ..." + vbCrLf + "Separar as palavras por virgula para" + vbCrLf + "(E) ou por ponto e virgula para (OU)" + vbCrLf + "Ex : [CANETA,PLASTICA;AZUL]" + vbCrLf + "ou   [AZUL;PLASTICA CANETA]" + vbCrLf + vbCrLf + vbCrLf + "LOCALIZAR NA LISTA", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
        If Palavra = "" Then
          Exit Sub
        End If
        Dim ListaTmp(99999)   As String
        Dim ListaOkTmp(99999) As String
        Dim ListaTmpQtd       As Single
        Dim ListaOkTmpQtd     As Single
        Dim PalavraItem(10)   As String
        Dim PalavraOk(10)     As Boolean
        Dim PalavraOkk        As Boolean
        Dim PalavraQtd        As Integer
        Dim PalavraTmp        As String
        PalavraTmp = "": PalavraQtd = 0
        For A = 1 To Len(Palavra)
            If Mid(Palavra, A, 1) = "," Or Mid(Palavra, A, 1) = ";" Then
               PalavraQtd = PalavraQtd + 1
               PalavraItem(PalavraQtd) = PalavraTmp
               PalavraTmp = ""
            Else
               PalavraTmp = PalavraTmp + Mid(Palavra, A, 1)
            End If
        Next A
        PalavraQtd = PalavraQtd + 1
        PalavraItem(PalavraQtd) = PalavraTmp
        LstClick = True
        Lista(Index).Visible = False
        ListaTmpQtd = 0
        ListaOkTmpQtd = 0
        For A = 0 To Lista(Index).ListCount - 1
            For B = 1 To PalavraQtd
                PalavraOk(B) = False
            Next B
            For B = 1 To PalavraQtd
                If InStr(Lista(Index).List(A), PalavraItem(B)) <> 0 Then
                   PalavraOk(B) = True
                End If
            Next B
            If InStr(Palavra, ",") <> 0 Then
               PalavraOkk = True
               For B = 1 To PalavraQtd
                   If PalavraOk(B) = False Then
                      PalavraOkk = False
                      Exit For
                   End If
               Next B
            Else
               PalavraOkk = False
               For B = 1 To PalavraQtd
                   If PalavraOk(B) = True Then
                      PalavraOkk = True
                      Exit For
                   End If
               Next B
            End If
            If PalavraOkk = True Or Lista(Index).Selected(A) = True Then
               ListaOkTmpQtd = ListaOkTmpQtd + 1
               ListaOkTmp(ListaOkTmpQtd) = Lista(Index).List(A)
            Else
               ListaTmpQtd = ListaTmpQtd + 1
               ListaTmp(ListaTmpQtd) = Lista(Index).List(A)
            End If
        Next A
        Lista(Index).Clear
        For A = 1 To ListaOkTmpQtd
            Lista(Index).AddItem (ListaOkTmp(A))
        Next A
        For A = 0 To Lista(Index).ListCount - 1
            Lista(Index).Selected(A) = True
        Next A
        For A = 1 To ListaTmpQtd
            Lista(Index).AddItem (ListaTmp(A))
        Next A
        Lista(Index).Visible = True
        DoEvents
        LstClick = False
        Exit Sub
    End If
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
        LstClick = True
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
        LstClick = False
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
        If Index < LstMax Then Lista(Index + 1).SetFocus
    End If
End Sub
Function CarregaLista(ByVal Index As Integer)
    '*********************************************************************************************************************************
    '************************************************** SELECOES FEITAS **************************************************************
    '*********************************************************************************************************************************
    If Index = 5 Then
       CmdImpOK.Enabled = True
       Exit Function
    End If
    Screen.MousePointer = vbHourglass
    '*********************************************************************************************************************************
    If ChkConta.Value = 1 Then Index = 4
    '*********************************************************************************************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '*********************************************************************************************************************************
    If Index = 1 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " Codigo AS Codigo," + Chr(13)
        SQL = SQL + " Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadCCusto" + Chr(13)
        SQL = SQL + " WHERE Codigo IN(" + Chr(13)
        SQL = SQL + "                  SELECT S.CCusto" + Chr(13)
        SQL = SQL + "                  FROM  ContLancamento P,ContLancamentoCCusto S" + Chr(13)
        SQL = SQL + "                  WHERE P.Registro = S.Registro" + Chr(13)
        SQL = SQL + "                  AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        If FraData.Visible = False Then
           SQL = SQL + "                  AND   P.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
        Else
           SQL = SQL + "                  AND   P.Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
        End If
        SQL = SQL + "                  GROUP BY S.CCusto" + Chr(13)
'        If FraData.Visible = False Then
            SQL = SQL + "                  UNION" + Chr(13)
            SQL = SQL + "                  SELECT CCusto" + Chr(13)
            SQL = SQL + "                  FROM  ContPlanoSaldoCC" + Chr(13)
            SQL = SQL + "                  WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                  AND   MesAno =  " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + "                  AND   ABS(SaldoInicial)+ABS(Debito)+ABS(Credito)+ABS(SaldoFinal) >0" + Chr(13)
            SQL = SQL + "                  GROUP BY CCusto" + Chr(13)
'       End If
        SQL = SQL + "                 ) "
        SQL = " SELECT DISTINCT Codigo,TRIM(Nome) AS Nome FROM (" + SQL + ") A"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
               If ListaClass(Index) = False Then
                  Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(120), 120) + TblCons("Codigo"))
               Else
                  Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(120), 120) + TblCons("Codigo"))
               End If
               TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não há registros para esta seleção", , "Atenção ! ! !"
            Me.Show: DoEvents
        End If
        Set TblCons = Nothing
    End If
     '*********************************************************************************************************************************
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " P.Lote AS Codigo," + Chr(13)
        SQL = SQL + " CASE" + Chr(13)
        SQL = SQL + "     WHEN P.Lote = '899000' THEN 'CUSTO MERCADORIA VENDIDA'" + Chr(13)
        SQL = SQL + "     WHEN P.Lote = '888888' THEN 'FOLHA DE PAGAMENTO'" + Chr(13)
        SQL = SQL + " ELSE" + Chr(13)
        SQL = SQL + "       NVL(V.Nome,'SEM TIPO MOVIMENTO')" + Chr(13)
        SQL = SQL + " END  AS Nome" + Chr(13)
        SQL = SQL + "           FROM ContLancamento       P" + Chr(13)
        SQL = SQL + "          INNER JOIN ContLancamentoCCusto S" + Chr(13)
        SQL = SQL + "             ON P.Registro = S.Registro" + Chr(13)
        SQL = SQL + "           LEFT JOIN CadTipoMovimento V" + Chr(13)
        SQL = SQL + "             ON P.TipoMovimento = V.Codigo" + Chr(13)
        SQL = SQL + "          WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        If FraData.Visible = False Then
           SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
        Else
           SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "S.CCusto") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " P.Lote," + Chr(13)
        SQL = SQL + " CASE" + Chr(13)
        SQL = SQL + "     WHEN P.Lote = '899000' THEN 'CUSTO MERCADORIA VENDIDA'" + Chr(13)
        SQL = SQL + "     WHEN P.Lote = '888888' THEN 'FOLHA DE PAGAMENTO'" + Chr(13)
        SQL = SQL + " ELSE" + Chr(13)
        SQL = SQL + "       NVL(V.Nome,'SEM TIPO MOVIMENTO')" + Chr(13)
        SQL = SQL + " END" + Chr(13)
        Tentativa = 0
GI2:
        SQL = " SELECT DISTINCT Codigo,TRIM(Nome) AS Nome FROM (" + SQL + ") A"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Tentativa = Tentativa + 1
            If Tentativa < 3 Then GoTo GI2
            MsgBox "Não existe lançamentos para este filtro.", vbExclamation, "Atenção"
            Screen.MousePointer = 0
            Exit Function
        End If
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(500), 500) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(500), 500) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '*********************************************************************************************************************************
    If Index = 3 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " P.Sigla AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome  AS Nome" + Chr(13)
        
        
SQL = SQL + "           FROM ContLancamento P" + Chr(13)
SQL = SQL + "          INNER JOIN ContSigla V" + Chr(13)
SQL = SQL + "             ON P.Sigla = V.Codigo" + Chr(13)
SQL = SQL + "          INNER JOIN ContLancamentoCCusto S" + Chr(13)
SQL = SQL + "             ON P.Registro = S.Registro" + Chr(13)
SQL = SQL + "           LEFT JOIN CadTipoMovimento T" + Chr(13)
SQL = SQL + "             ON P.TipoMovimento = V.Codigo" + Chr(13)
SQL = SQL + "          WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        
        
        
        
        
        
        
 
        If FraData.Visible = False Then
           SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
        Else
           SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "S.CCusto") + Chr(13)
        SQL = SQL + Replace(UCase(PLstSel("A", Lista(2), LstTam(2), "R", True, "TO_NUMBER(P.Lote)")), "FILTRO", "TO_NUMBER(FILTRO)") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " P.Sigla," + Chr(13)
        SQL = SQL + " V.Nome"
        Tentativa = 0
GI3:
        SQL = " SELECT DISTINCT Codigo,TRIM(Nome) AS Nome FROM (" + SQL + ") A"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Tentativa = Tentativa + 1
            If Tentativa < 3 Then GoTo GI3
            MsgBox "Não existe lançamentos para este filtro.", vbExclamation, "Atenção"
            Screen.MousePointer = 0
            Exit Function
        End If
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(500), 500) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(500), 500) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '*********************************************************************************************************************************
    If Index = 4 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " V.Classificacao AS Codigo," + Chr(13)
        SQL = SQL + " V.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  ContLancamento P,ContLancamentoCCusto S,ContPlano V" + Chr(13)
        SQL = SQL + " WHERE P.Registro = S.Registro" + Chr(13)
        SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        If FraData.Visible = False Then
           SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
        Else
           SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
        End If
        SQL = SQL + " AND   P.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + " AND   P.Debite = V.Redutor" + Chr(13)
        If ChkConta.Value = 0 Then
            SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "S.CCusto") + Chr(13)
            SQL = SQL + Replace(UCase(PLstSel("A", Lista(2), LstTam(2), "R", True, "TO_NUMBER(P.Lote)")), "FILTRO", "TO_NUMBER(FILTRO)") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Sigla") + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Classificacao," + Chr(13)
        SQL = SQL + " V.Descricao" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " V.Classificacao AS Codigo," + Chr(13)
        SQL = SQL + " V.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  ContLancamento P,ContLancamentoCCusto S,ContPlano V" + Chr(13)
        SQL = SQL + " WHERE P.Registro = S.Registro" + Chr(13)
        SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        If FraData.Visible = False Then
           SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
        Else
           SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
        End If
        SQL = SQL + " AND   P.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + " AND   P.Credite = V.Redutor" + Chr(13)
        If ChkConta.Value = 0 Then
            SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "S.CCusto") + Chr(13)
            SQL = SQL + Replace(UCase(PLstSel("A", Lista(2), LstTam(2), "R", True, "TO_NUMBER(P.Lote)")), "FILTRO", "TO_NUMBER(FILTRO)") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Sigla") + Chr(13)
        End If
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Classificacao," + Chr(13)
        SQL = SQL + " V.Descricao" + Chr(13)
        If OptMov(1).Value = True Then
            SQL = SQL + " UNION" + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " V.Classificacao AS Codigo," + Chr(13)
            SQL = SQL + " V.Descricao||' (S/MOV-C/SDO)' AS Nome" + Chr(13)
            SQL = SQL + " FROM  ContPlanoSaldoCC P,ContPlano V" + Chr(13)
            SQL = SQL + " WHERE P.Redutor = V.Redutor" + Chr(13)
            SQL = SQL + " AND   P.Empresa = V.Empresa" + Chr(13)
            SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   P.MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   P.SaldoFinal <> 0" + Chr(13)
            SQL = SQL + " AND   NOT EXISTS (SELECT 1" + Chr(13)
            SQL = SQL + "                   FROM " + Chr(13)
            SQL = SQL + "                       (" + Chr(13)
            SQL = SQL + "                         SELECT Debite AS Redutor" + Chr(13)
            SQL = SQL + "                         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            If FraData.Visible = False Then
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
            Else
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
            End If
            SQL = SQL + "                         UNION" + Chr(13)
            SQL = SQL + "                         SELECT Credite" + Chr(13)
            SQL = SQL + "                         FROM  ContLancamento" + Chr(13)
            SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            If FraData.Visible = False Then
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
            Else
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
            End If
            SQL = SQL + "                       ) R" + Chr(13)
            SQL = SQL + "                   WHERE P.Redutor= R.Redutor" + Chr(13)
            SQL = SQL + "                  )" + Chr(13)
            If ChkConta.Value = 0 Then
               SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.CCusto") + Chr(13)
            End If
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " V.Classificacao," + Chr(13)
            SQL = SQL + " V.Descricao||' (S/MOV-C/SDO)'" + Chr(13)
        End If
        If OptMov(2).Value = True Then
            SQL = SQL + " UNION" + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " V.Classificacao AS Codigo," + Chr(13)
            SQL = SQL + " V.Descricao||' (S/MOV-C/SDO)' AS Nome" + Chr(13)
            SQL = SQL + " FROM  ContPlanoSaldoCC P,ContPlano V" + Chr(13)
            SQL = SQL + " WHERE P.Redutor = V.Redutor" + Chr(13)
            SQL = SQL + " AND   P.Empresa = V.Empresa" + Chr(13)
            SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   P.MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   P.SaldoFinal <> 0" + Chr(13)
            SQL = SQL + " AND   NOT EXISTS (SELECT 1" + Chr(13)
            SQL = SQL + "                   FROM " + Chr(13)
            SQL = SQL + "                       (" + Chr(13)
            SQL = SQL + "                         SELECT Debite AS Redutor" + Chr(13)
            SQL = SQL + "                         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            If FraData.Visible = False Then
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
            Else
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
            End If
            SQL = SQL + "                         UNION" + Chr(13)
            SQL = SQL + "                         SELECT Credite" + Chr(13)
            SQL = SQL + "                         FROM  ContLancamento" + Chr(13)
            SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            If FraData.Visible = False Then
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
            Else
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
            End If
            SQL = SQL + "                       ) R" + Chr(13)
            SQL = SQL + "                   WHERE P.Redutor= R.Redutor" + Chr(13)
            SQL = SQL + "                  )" + Chr(13)
            If ChkConta.Value = 0 Then
                SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.CCusto") + Chr(13)
            End If
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " V.Classificacao," + Chr(13)
            SQL = SQL + " V.Descricao||' (S/MOV-C/SDO)'" + Chr(13)
            SQL = SQL + " UNION" + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " V.Classificacao AS Codigo," + Chr(13)
            SQL = SQL + " V.Descricao||' (S/MOV-S/SDO)' AS Nome" + Chr(13)
            SQL = SQL + " FROM  ContPlanoSaldo P,ContPlano V" + Chr(13)
            SQL = SQL + " WHERE P.Redutor = V.Redutor" + Chr(13)
            SQL = SQL + " AND   P.Empresa = V.Empresa" + Chr(13)
            SQL = SQL + " AND   P.Elementar = 'E'" + Chr(13)
            SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   P.MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   ABS(P.SaldoInicial) + ABS(P.Debito) + ABS(P.Credito) + ABS(P.SaldoFinal) = 0" + Chr(13)
            SQL = SQL + " AND   NOT EXISTS (SELECT 1" + Chr(13)
            SQL = SQL + "                   FROM " + Chr(13)
            SQL = SQL + "                       (" + Chr(13)
            SQL = SQL + "                         SELECT Debite AS Redutor" + Chr(13)
            SQL = SQL + "                         FROM ContLancamento" + Chr(13)
            SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            If FraData.Visible = False Then
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
            Else
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
            End If
            SQL = SQL + "                         UNION" + Chr(13)
            SQL = SQL + "                         SELECT Credite" + Chr(13)
            SQL = SQL + "                         FROM  ContLancamento" + Chr(13)
            SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            If FraData.Visible = False Then
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
            Else
                SQL = SQL + "                         AND   Data " + MSqlDatBt(DatIni, TxtDataFin) + Chr(13)
            End If
            SQL = SQL + "                       ) R" + Chr(13)
            SQL = SQL + "                   WHERE P.Redutor= R.Redutor" + Chr(13)
            SQL = SQL + "                  )" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " V.Classificacao," + Chr(13)
            SQL = SQL + " V.Descricao||' (S/MOV-S/SDO)'" + Chr(13)
        End If
       'SQL = " SELECT DISTINCT Codigo,TRIM(Nome) AS Nome FROM (" + SQL + ") A"
        If ListaClass(Index) = False Then
           SQL = " SELECT DISTINCT Codigo,TRIM(Nome) AS Nome FROM (" + SQL + ") A"
           SQL = SQL + " ORDER BY Codigo"
        Else
           SQL = " SELECT DISTINCT TRIM(Nome) AS Nome,Codigo FROM (" + SQL + ") A"
           SQL = SQL + " ORDER BY TRIM(Nome)"
        End If

        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
               If ListaClass(Index) = False Then
                  Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + MDecode(MNull(TblCons("Nome")), "", "NÃO DEFINIDO", MNull(TblCons("Nome"))) + Space(500), 500) + TblCons("Codigo"))
               Else
                  Lista(Index).AddItem (Left(Trim(MDecode(MNull(TblCons("Nome")), "", "NÃO DEFINIDO", MNull(TblCons("Nome")))) + "-" + TblCons("Codigo") + Space(500), 500) + TblCons("Codigo"))
               End If
               TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '******************************************************
    If Index = 4 Then
        CmdLista(Index * 10 + 0).Enabled = True
    End If
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '******************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '******************************************************
    Screen.MousePointer = 0
End Function
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Gravando WorkEmpObs...": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Selecao = ""
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,Filtro)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + AspTip + TblWorkEmp("Empresa") + AspTip + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(Selecao, 2048)) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Limpando Tabela...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoCCRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoCC"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Lançamentos de Débitos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContRazaoRel (" + Chr(13)
    SQL = SQL + " REGISTRO              VARCHAR2(10)  ," + Chr(13)
    SQL = SQL + " DATA                  DATE          ," + Chr(13)
    SQL = SQL + " EMPRESA               VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " LOTE                  VARCHAR2(6)   ," + Chr(13)
    SQL = SQL + " DOCUMENTO             VARCHAR2(9)   ," + Chr(13)
    SQL = SQL + " CCUSTO                VARCHAR2(5)   ," + Chr(13)
    SQL = SQL + " CLASSIFICACAO         VARCHAR2(13)  ," + Chr(13)
    SQL = SQL + " DESCRICAO             VARCHAR2(50)  ," + Chr(13)
    SQL = SQL + " CLASSIFICACAOCPARTIDA VARCHAR2(13)  ," + Chr(13)
    SQL = SQL + " DESCRICAOCPARTIDA     VARCHAR2(50)  ," + Chr(13)
    SQL = SQL + " HISTORICO             VARCHAR2(512) ," + Chr(13)
    SQL = SQL + " VRANTERIOR            NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " VRANTERIORCCUSTO      NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " VRDEBITE              NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " VRCREDITE             NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " VRATUAL               NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " VRATUALCCUSTO         NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel " + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT  " + Chr(13)
    SQL = SQL + " L.Registro AS Registro ," + Chr(13)
    SQL = SQL + " L.Data AS Data ," + Chr(13)
    SQL = SQL + " L.Empresa AS Empresa ," + Chr(13)
    SQL = SQL + " L.Lote AS Lote ," + Chr(13)
    SQL = SQL + " (CASE" + Chr(13)
    SQL = SQL + "     WHEN" + Chr(13)
    SQL = SQL + "         INSTR(L.Historico,'DOC.N.') <> 0" + Chr(13)
    SQL = SQL + "     THEN" + Chr(13)
    SQL = SQL + "         SUBSTR(L.Historico, INSTR(L.Historico, 'DOC.N.') + 6, 9)" + Chr(13)
    SQL = SQL + "     ELSE" + Chr(13)
    SQL = SQL + "         '         '" + Chr(13)
    SQL = SQL + "     END" + Chr(13)
    SQL = SQL + " ) AS Documento ," + Chr(13)
    SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
    SQL = SQL + " P.Classificacao  AS Classificacao ," + Chr(13)
    SQL = SQL + " P.Descricao AS Descricao ," + Chr(13)
    SQL = SQL + " X.Classificacao  AS Classificacaocpartida ," + Chr(13)
    SQL = SQL + " X.Descricao AS Descricaocpartida ," + Chr(13)
    SQL = SQL + " L.Historico AS Historico ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
    SQL = SQL + " SUM(C.Valor) AS VrDebite ," + Chr(13)
    SQL = SQL + " 0 AS VrCredite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual ," + Chr(13)
    SQL = SQL + " 0 AS VrAtualCCusto" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " ContLancamento L," + Chr(13)
    SQL = SQL + " ContLancamentoCCusto C," + Chr(13)
    SQL = SQL + " ContPlano P," + Chr(13)
    SQL = SQL + " ContPlano X" + Chr(13)
    SQL = SQL + " WHERE L.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = P.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Debite   = P.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = X.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Credite  = X.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    L.Data " + MSqlDatBt(DatIni, DatFim)
    If ChkConta.Value = 0 Then
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "C.CCusto") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "L.Lote") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "L.Sigla") + Chr(13)
    End If
    SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "P.Classificacao") + Chr(13)
    SQL = SQL + " AND    C.DC = " + MSqlStr("D") + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + "  L.Registro," + Chr(13)
    SQL = SQL + "  L.Data," + Chr(13)
    SQL = SQL + "  L.Empresa," + Chr(13)
    SQL = SQL + "  L.Lote," + Chr(13)
    SQL = SQL + "  (CASE" + Chr(13)
    SQL = SQL + "      WHEN" + Chr(13)
    SQL = SQL + "          INSTR(L.Historico,'DOC.N.') <> 0" + Chr(13)
    SQL = SQL + "      THEN" + Chr(13)
    SQL = SQL + "          SUBSTR(L.Historico, INSTR(L.Historico, 'DOC.N.') + 6, 9)" + Chr(13)
    SQL = SQL + "      ELSE" + Chr(13)
    SQL = SQL + "          '         '" + Chr(13)
    SQL = SQL + "      END" + Chr(13)
    SQL = SQL + "  ) ," + Chr(13)
    SQL = SQL + "  C.CCusto," + Chr(13)
    SQL = SQL + "  P.Classificacao," + Chr(13)
    SQL = SQL + "  P.Descricao," + Chr(13)
    SQL = SQL + "  X.Classificacao," + Chr(13)
    SQL = SQL + "  X.Descricao," + Chr(13)
    SQL = SQL + "  L.Historico" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Lançamentos de Créditos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT  " + Chr(13)
    SQL = SQL + " L.Registro AS Registro ," + Chr(13)
    SQL = SQL + " L.Data AS Data ," + Chr(13)
    SQL = SQL + " L.Empresa AS Empresa ," + Chr(13)
    SQL = SQL + " L.Lote AS Lote ," + Chr(13)
    SQL = SQL + " (CASE" + Chr(13)
    SQL = SQL + "     WHEN" + Chr(13)
    SQL = SQL + "         INstr(L.Historico,'DOC.N.') <> 0" + Chr(13)
    SQL = SQL + "     THEN" + Chr(13)
    SQL = SQL + "         Substr(L.Historico, INstr(L.Historico, 'DOC.N.') + 6, 9)" + Chr(13)
    SQL = SQL + "     ELSE" + Chr(13)
    SQL = SQL + "         '         '" + Chr(13)
    SQL = SQL + "     END" + Chr(13)
    SQL = SQL + " ) AS Documento ," + Chr(13)
    SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
    SQL = SQL + " P.Classificacao  AS Classificacao ," + Chr(13)
    SQL = SQL + " P.Descricao AS Descricao ," + Chr(13)
    SQL = SQL + " X.Classificacao  AS Classificacaocpartida ," + Chr(13)
    SQL = SQL + " X.Descricao AS Descricaocpartida ," + Chr(13)
    SQL = SQL + " L.Historico AS Historico ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
    SQL = SQL + " 0 AS VrCredite ," + Chr(13)
    SQL = SQL + " SUM(C.Valor) AS VrDebite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual ," + Chr(13)
    SQL = SQL + " 0 AS VrAtualCCusto" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " ContLancamento L," + Chr(13)
    SQL = SQL + " ContLancamentoCCusto C," + Chr(13)
    SQL = SQL + " ContPlano P," + Chr(13)
    SQL = SQL + " ContPlano X" + Chr(13)
    SQL = SQL + " WHERE L.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = P.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Credite  = P.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = X.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Debite   = X.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    L.Data " + MSqlDatBt(DatIni, DatFim)
    If ChkConta.Value = 0 Then
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "C.CCusto") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "L.Lote") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "L.Sigla") + Chr(13)
    End If
    SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "P.Classificacao") + Chr(13)
    SQL = SQL + " AND    C.DC = " + MSqlStr("C") + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + "  L.Registro," + Chr(13)
    SQL = SQL + "  L.Data," + Chr(13)
    SQL = SQL + "  L.Empresa," + Chr(13)
    SQL = SQL + "  L.Lote," + Chr(13)
    SQL = SQL + "  (CASE" + Chr(13)
    SQL = SQL + "      WHEN" + Chr(13)
    SQL = SQL + "          INSTR(L.Historico,'DOC.N.') <> 0" + Chr(13)
    SQL = SQL + "      THEN" + Chr(13)
    SQL = SQL + "          SUBSTR(L.Historico, INSTR(L.Historico, 'DOC.N.') + 6, 9)" + Chr(13)
    SQL = SQL + "      ELSE" + Chr(13)
    SQL = SQL + "          '         '" + Chr(13)
    SQL = SQL + "      END" + Chr(13)
    SQL = SQL + "  ) ," + Chr(13)
    SQL = SQL + "  C.CCusto," + Chr(13)
    SQL = SQL + "  P.Classificacao," + Chr(13)
    SQL = SQL + "  P.Descricao," + Chr(13)
    SQL = SQL + "  X.Classificacao," + Chr(13)
    SQL = SQL + "  X.Descricao," + Chr(13)
    SQL = SQL + "  L.Historico" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If OptMov(1).Value = True Or OptMov(2).Value = True Then
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + MSqlStr("0000000000") + " AS Registro ," + Chr(13)
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + " AS Data ," + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS Lote ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS Documento ," + Chr(13)
        SQL = SQL + MSqlStr("00000") + " AS CCusto ," + Chr(13)
        SQL = SQL + " Classificacao ," + Chr(13)
        SQL = SQL + " Descricao ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS ClassificacaoCPartida ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS DescricaoCPartida ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS Historico ," + Chr(13)
        SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
        SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
        SQL = SQL + " 0 AS VrDebite ," + Chr(13)
        SQL = SQL + " 0 AS VrCredite ," + Chr(13)
        SQL = SQL + " 0 AS VrAtual ," + Chr(13)
        SQL = SQL + " 0 AS VrAtualCCusto " + Chr(13)
        SQL = SQL + " FROM ContPlano " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "Classificacao") + Chr(13)
        SQL = SQL + " AND   Classificacao NOT IN (SELECT Classificacao FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + MSqlStr("0000000000") + " AS Registro ," + Chr(13)
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + " AS Data ," + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS Lote ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS Documento ," + Chr(13)
        SQL = SQL + MSqlStr("00000") + " AS CCusto ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS ClassificacaoCPartida ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS DescricaoCPartida ," + Chr(13)
        SQL = SQL + " Classificacao ," + Chr(13)
        SQL = SQL + " Descricao ," + Chr(13)
        SQL = SQL + MSqlStr(" ") + " AS Historico ," + Chr(13)
        SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
        SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
        SQL = SQL + " 0 AS VrDebite ," + Chr(13)
        SQL = SQL + " 0 AS VrCredite ," + Chr(13)
        SQL = SQL + " 0 AS VrAtual ," + Chr(13)
        SQL = SQL + " 0 AS VrAtualCCusto " + Chr(13)
        SQL = SQL + " FROM ContPlano " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "Classificacao") + Chr(13)
        SQL = SQL + " AND   Classificacao NOT IN (SELECT ClassificacaoCPartida FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Me.Caption = "Gerando Indice de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_ContRazaoRel_Cla ON " + "T" + UsuarioCodigo + "_ContRazaoRel (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Movimentos de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo (" + Chr(13)
    SQL = SQL + " CLASSIFICACAO         VARCHAR2(13)  ," + Chr(13)
    SQL = SQL + " VRANTERIOR            NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " VRDEBITE              NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " VRCREDITE             NUMBER(16,4)  ," + Chr(13)
    SQL = SQL + " VRATUAL               NUMBER(16,4)  )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRelSdo" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " SUM(VrDebite) AS VrDebite ," + Chr(13)
    SQL = SQL + " SUM(VrCredite) AS VrCredite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual " + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " GROUP BY Classificacao " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Indice da Totalização de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_ContRazaoRelSdo.Cla ON " + "T" + UsuarioCodigo + "_ContRazaoRelSdo (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldo Anterior da Totalização de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrAnterior = (SELECT SUM(ContPlanoSaldoCC.SaldoInicial)" + Chr(13)
    SQL = SQL + "               FROM  ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "               WHERE ContPlanoSaldoCC.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.Classificacao = " + "T" + UsuarioCodigo + "_ContRazaoRelSdo.Classificacao " + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.MesAno = " + MSqlStr(Format(DatIni, "MMYY")) + Chr(13)
    If ChkConta.Value = 0 Then
        SQL = SQL + "               " + PLstSel("A", Lista(1), 5, "R", True, "ContPlanoSaldoCC.CCusto") + Chr(13)
    End If
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (" + Chr(13)
    SQL = SQL + "               SELECT 1 " + Chr(13)
    SQL = SQL + "               FROM  ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "               WHERE ContPlanoSaldoCC.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.Classificacao = " + "T" + UsuarioCodigo + "_ContRazaoRelSdo.Classificacao " + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    If ChkConta.Value = 0 Then
       SQL = SQL + "               " + PLstSel("A", Lista(1), 5, "R", True, "ContPlanoSaldoCC.CCusto") + Chr(13)
    End If
    SQL = SQL + "              )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldo Atual da Totalização de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrAnterior = 0" + Chr(13)
    SQL = SQL + " WHERE VrAnterior IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrDebite = 0" + Chr(13)
    SQL = SQL + " WHERE VrDebite IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrCredite = 0" + Chr(13)
    SQL = SQL + " WHERE VrCredite IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrAtual = VrAnterior - VrDebite + VrCredite "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Excluindo Lançamentos Zerados ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContRazaoRel " + Chr(13)
    SQL = SQL + " WHERE Classificacao < " + MSqlStr("10000000000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Excluindo Saldos Zerados ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo " + Chr(13)
    SQL = SQL + " WHERE Classificacao < " + MSqlStr("10000000000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If TotalDiario = True Then
        SQL = "SELECT ROWID AS ID, Classificacao , VrAnterior , VrDebite , VrCredite " + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
        SQL = SQL + " ORDER BY Classificacao , Data , Registro"
        
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            AC = ""
            While Not (TblCons.EOF)
                Termometro.Value = Termometro.Value + 1
                If TblCons("Classificacao") <> AC Then
                    SQL = "SELECT SUM(SaldoInicial) AS SaldoInicial " + Chr(13)
                    SQL = SQL + " FROM  ContPlanoSaldoCC" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(DatIni, "MMYY")) + Chr(13)
                    SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons("Classificacao")) + Chr(13)
                    If ChkConta.Value = 0 Then
                        SQL = SQL + " " + PLstSel("A", Lista(1), 5, "R", True, "CCusto") + Chr(13)
                    End If
                    Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsSdo.EOF) Then
                           SdoC = MVal(TblConsSdo("SaldoInicial"))
                    Else
                           SdoC = 0
                    End If
                    Set TblConsSdo = Nothing
                    AC = TblCons("Classificacao")
                    '************************************************************************************************************
                    Me.Caption = "Ajustando Saldos Diarios : " + TblCons("Classificacao") + " ...": DoEvents
                    '************************************************************************************************************
                End If
                '****************************************************************************************************************
                SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRel SET" + Chr(13)
                SQL = SQL + " VrAnterior = " + MSqlNum(SdoC) + " , " + Chr(13)
                SdoC = SdoC - TblCons("VrDebite") + TblCons("VrCredite")
                SQL = SQL + " VrAtual = " + MSqlNum(SdoC) + Chr(13)
                SQL = SQL + " WHERE ROWID = " + MSqlStr(TblCons("ID"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        Termometro.Visible = False
    End If
    '****************************************************************************************************************************
    If FiltroDiario = True Then
        '************************************************************************************************************************
        Me.Caption = "Criando Indice Data ...": DoEvents
        '************************************************************************************************************************
        SQL = " CREATE INDEX IX_ContRazaoRel_Dat ON " + "T" + UsuarioCodigo + "_ContRazaoRel (Data) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = "Ajustando Movimentos Diarios ...": DoEvents
        '************************************************************************************************************************
        SQL = " DELETE " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
        SQL = SQL + " WHERE Data <" + MSqlDat(TxtDataIni) + Chr(13)
        SQL = SQL + " OR    Data >" + MSqlDat(TxtDataFin)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = "Buscando Saldo Inicial ...": DoEvents
        '************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoTmp" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdoTmp AS" + Chr(13)
        SQL = SQL + " SELECT Classificacao,VrAnterior AS SaldoInicial" + Chr(13)
        SQL = SQL + " FROM   ContRazaoRel" + Chr(13)
        SQL = SQL + " WHERE (Registro,Classificacao,Data) IN (" + Chr(13)
        SQL = SQL + "                                         SELECT MIN(Registro) AS Registro,Classificacao,Data" + Chr(13)
        SQL = SQL + "                                         FROM " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
        SQL = SQL + "                                         WHERE (Data,Classificacao) IN (SELECT MIN(Data) AS Data,Classificacao" + Chr(13)
        SQL = SQL + "                                                                         FROM " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
        SQL = SQL + "                                                                         GROUP BY Classificacao" + Chr(13)
        SQL = SQL + "                                                                       )" + Chr(13)
        SQL = SQL + "                                         GROUP BY Classificacao,Data" + Chr(13)
        SQL = SQL + "                                       )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = "Criando Indice Classificacao ...": DoEvents
        '************************************************************************************************************************
        SQL = " CREATE INDEX IX_ContRazaoRelSdoTmp_Cla ON " + "T" + UsuarioCodigo + "_ContRazaoRelSdoTmp (Classificacao) COMPUTE STATISTICS NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = "Ajustando Saldo Inicial ...": DoEvents
        '************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo @@S@@ SET " + Chr(13)
        SQL = SQL + " @@S.@@VrAnterior = (SELECT T.SaldoInicial" + Chr(13)
        SQL = SQL + "                     FROM  " + "T" + UsuarioCodigo + "_ContRazaoRelSdoTmp T" + Chr(13)
        SQL = SQL + "                     WHERE @@S.@@Classificacao = T.Classificacao" + Chr(13)
        SQL = SQL + "                    )" + Chr(13)
        SQL = SQL + " WHERE EXISTS (" + Chr(13)
        SQL = SQL + "               SELECT 1 " + Chr(13)
        SQL = SQL + "               FROM  " + "T" + UsuarioCodigo + "_ContRazaoRelSdoTmp X" + Chr(13)
        SQL = SQL + "               WHERE @@S.@@Classificacao = X.Classificacao" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = "Ajustando Debitos ...": DoEvents
        '************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo @@S@@ SET " + Chr(13)
        SQL = SQL + " @@S.@@VrDebite = (SELECT SUM(T.VrDebite)" + Chr(13)
        SQL = SQL + "                   FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel T" + Chr(13)
        SQL = SQL + "                   WHERE @@S.@@Classificacao = T.Classificacao" + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + " WHERE EXISTS (" + Chr(13)
        SQL = SQL + "               SELECT 1 " + Chr(13)
        SQL = SQL + "               FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel X" + Chr(13)
        SQL = SQL + "               WHERE @@S.@@Classificacao = X.Classificacao" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = "Ajustando Creditos...": DoEvents
        '************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo @@S@@ SET " + Chr(13)
        SQL = SQL + " @@S.@@VrCredite = (SELECT SUM(T.VrCredite)" + Chr(13)
        SQL = SQL + "                    FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel T" + Chr(13)
        SQL = SQL + "                    WHERE @@S.@@Classificacao = T.Classificacao" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + " WHERE EXISTS (" + Chr(13)
        SQL = SQL + "               SELECT 1 " + Chr(13)
        SQL = SQL + "               FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel X" + Chr(13)
        SQL = SQL + "               WHERE @@S.@@Classificacao = X.Classificacao" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = "Ajustando Saldo Atual...": DoEvents
        '************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
        SQL = SQL + " VrAnterior = 0" + Chr(13)
        SQL = SQL + " WHERE VrAnterior IS NULL"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
        SQL = SQL + " VrDebite = 0" + Chr(13)
        SQL = SQL + " WHERE VrDebite IS NULL"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
        SQL = SQL + " VrCredite = 0" + Chr(13)
        SQL = SQL + " WHERE VrCredite IS NULL"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo S SET " + Chr(13)
        SQL = SQL + " VrAtual = VrAnterior - VrDebite + VrCredite"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Rpt = Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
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
    If UCase(Rpt) = UCase("ContRazaoConta.rpt") Then
        '************************************************************************************************************************
        Sql_ContRazaoConta
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContRazaoAnalitico.rpt") Then
        '************************************************************************************************************************
        Sql_ContRazaoAnalitico
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContRazaoContaDCS.rpt") Then
        '************************************************************************************************************************
        Sql_ContRazaoContaDCS
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Sql_ContRazaoConta()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Registro," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Data," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Lote," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Documento," + Chr(13)
    SQL = SQL + "     ContRazaoRel.CCusto," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContRazaoRel.ClassificacaoCpartida," + Chr(13)
    SQL = SQL + "     ContRazaoRel.DescricaoCpartida," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Historico," + Chr(13)
    SQL = SQL + "     ContRazaoRel.VrDebite," + Chr(13)
    SQL = SQL + "     ContRazaoRel.VrCredite," + Chr(13)
    SQL = SQL + "     ContRazaoRel.VrAtual," + Chr(13)
    SQL = SQL + "     ContRazaoRelSdo.VrAnterior," + Chr(13)
    SQL = SQL + "     ContRazaoRelSdo.VrAtual," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContRazaoRel ContRazaoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContRazaoRelSdo ContRazaoRelSdo," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Classificacao = ContRazaoRelSdo.Classificacao AND" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Empresa = WorkEmpRel.Empresa AND" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Empresa = CadEmpresa.Codigo AND" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Empresa = WorkEmpObs.Empresa AND" + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Classificacao ASC," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Data ASC," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Registro ASC" + Chr(13)
End Sub
Private Sub Sql_ContRazaoAnalitico()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Registro," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Data," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Lote," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Documento," + Chr(13)
    SQL = SQL + "     ContRazaoRel.CCusto," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContRazaoRel.ClassificacaoCpartida," + Chr(13)
    SQL = SQL + "     ContRazaoRel.DescricaoCpartida," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Historico," + Chr(13)
    SQL = SQL + "     ContRazaoRel.VrDebite," + Chr(13)
    SQL = SQL + "     ContRazaoRel.VrCredite," + Chr(13)
    SQL = SQL + "     ContRazaoRelSdo.VrAnterior," + Chr(13)
    SQL = SQL + "     ContRazaoRelSdo.VrAtual," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContRazaoRel ContRazaoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContRazaoRelSdo ContRazaoRelSdo," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContRazaoRel.Classificacao = ContRazaoRelSdo.Classificacao" + Chr(13)
    SQL = SQL + " AND   ContRazaoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContRazaoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContRazaoRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Classificacao ASC," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Data ASC," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Lote ASC," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Registro ASC" + Chr(13)
End Sub
Private Sub Sql_ContRazaoContaDCS()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Registro," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Data," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Lote," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Documento," + Chr(13)
    SQL = SQL + "     ContRazaoRel.CCusto," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContRazaoRel.ClassificacaoCpartida," + Chr(13)
    SQL = SQL + "     ContRazaoRel.DescricaoCpartida," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Historico," + Chr(13)
    SQL = SQL + "     ContRazaoRel.VrDebite," + Chr(13)
    SQL = SQL + "     ContRazaoRel.VrCredite," + Chr(13)
    SQL = SQL + "     ContRazaoRel.VrAtual," + Chr(13)
    SQL = SQL + "     ContRazaoRelSdo.VrAnterior," + Chr(13)
    SQL = SQL + "     ContRazaoRelSdo.VrAtual," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContRazaoRel ContRazaoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContRazaoRelSdo ContRazaoRelSdo," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContRazaoRel.Classificacao = ContRazaoRelSdo.Classificacao" + Chr(13)
    SQL = SQL + " AND   ContRazaoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContRazaoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContRazaoRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContRazaoRel.Classificacao ASC," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Data ASC," + Chr(13)
    SQL = SQL + "     ContRazaoRel.Registro ASC" + Chr(13)
End Sub
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
    TxtDataIni.BackColor = &H80000016
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataIni_LostFocus()
    TxtDataIni.BackColor = &H80000005
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
        '****************************************************************************************************************************
        DatIni = MDataPri(TxtDataIni)
        DatFim = MDataUlt(TxtDataFin)
        '****************************************************************************************************************************
        LimpaLista (0)
        '****************************************************************************************************************************
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
    TxtDataFin.BackColor = &H80000016
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataFin_LostFocus()
    TxtDataFin.BackColor = &H80000005
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        '****************************************************************************************************************************
        DatIni = MDataPri(TxtDataIni)
        DatFim = MDataUlt(TxtDataFin)
        '****************************************************************************************************************************
        LimpaLista (0)
        '****************************************************************************************************************************
    End If
End Sub

Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
 Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub CmdRazaoCCusto_Click()
    FrmContRazaoCCusto.Show
End Sub
Private Sub CmdRazaoAnt_Click()
    FrmContRazaoAnt.Show
End Sub
