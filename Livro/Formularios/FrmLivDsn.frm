VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivDsn 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Declaração do Simples Nacional-Portaria CAT 16/02/2009"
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
   Icon            =   "FrmLivDsn.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11245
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
      Begin VB.Frame FraDsn 
         Height          =   6135
         Left            =   10440
         TabIndex        =   24
         Top             =   5070
         Width           =   11115
         Begin VB.ListBox ListaEmp 
            BackColor       =   &H80000018&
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
            Left            =   4290
            Sorted          =   -1  'True
            TabIndex        =   43
            Top             =   375
            Width           =   6550
         End
         Begin VB.Frame FraItemPrincipal 
            Caption         =   "FraItemPrincipal"
            Height          =   3105
            Left            =   390
            TabIndex        =   25
            Top             =   1740
            Width           =   10500
            Begin VB.Frame FraItem 
               Caption         =   "FraItem"
               Height          =   2800
               Left            =   150
               TabIndex        =   26
               Top             =   180
               Width           =   10300
               Begin VB.HScrollBar ScrollItem 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   41
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraItemBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   37
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   38
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivDsn.frx":08CA
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   39
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivDsn.frx":0BE4
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   40
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivDsn.frx":0D3E
                  End
               End
               Begin VB.Frame FraItemBase 
                  Caption         =   "FraItemBase"
                  Height          =   2100
                  Left            =   600
                  TabIndex        =   31
                  Top             =   180
                  Width           =   9500
                  Begin VB.Frame FraItemNavega 
                     Caption         =   "FraItemNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   35
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridItem 
                        Bindings        =   "FrmLivDsn.frx":12D8
                        Height          =   1425
                        Left            =   90
                        TabIndex        =   36
                        Top             =   240
                        Width           =   13200
                        _ExtentX        =   23283
                        _ExtentY        =   2514
                        _Version        =   393216
                        AllowUpdate     =   0   'False
                        BackColor       =   -2147483633
                        BorderStyle     =   0
                        HeadLines       =   1
                        RowHeight       =   15
                        FormatLocked    =   -1  'True
                        BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   8.25
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   8.25
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        ColumnCount     =   2
                        BeginProperty Column00 
                           DataField       =   "Mesano"
                           Caption         =   "Mes Ano"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   ""
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column01 
                           DataField       =   "Aliquota"
                           Caption         =   "Aliquota"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0000"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        SplitCount      =   1
                        BeginProperty Split0 
                           ScrollBars      =   0
                           BeginProperty Column00 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraItemDados 
                     Caption         =   "                                                                                           FraItemDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   32
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        TabIndex        =   34
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   33
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdItemFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivDsn.frx":12F0
                  Style           =   1  'Graphical
                  TabIndex        =   30
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivDsn.frx":1BBA
                  Style           =   1  'Graphical
                  TabIndex        =   29
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivDsn.frx":2484
                  Style           =   1  'Graphical
                  TabIndex        =   28
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivDsn.frx":2D4E
                  Style           =   1  'Graphical
                  TabIndex        =   27
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdItemScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   42
                  Top             =   420
                  Width           =   285
                  _ExtentX        =   503
                  _ExtentY        =   2355
                  _Version        =   393216
                  OLEDropMode     =   1
                  Orientation     =   1
                  TickStyle       =   3
               End
            End
         End
         Begin Threed.SSCommand CmdSairAliq 
            Height          =   525
            Left            =   360
            TabIndex        =   45
            ToolTipText     =   "Sair"
            Top             =   5490
            Width           =   10545
            _Version        =   65536
            _ExtentX        =   18600
            _ExtentY        =   926
            _StockProps     =   78
            Outline         =   0   'False
            Picture         =   "FrmLivDsn.frx":3618
         End
         Begin VB.Label Label13 
            Alignment       =   2  'Center
            Caption         =   $"FrmLivDsn.frx":3932
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   540
            Left            =   360
            TabIndex        =   46
            Top             =   4860
            Width           =   10530
         End
         Begin VB.Image Image2 
            Height          =   1125
            Left            =   390
            Picture         =   "FrmLivDsn.frx":39C3
            Stretch         =   -1  'True
            Top             =   450
            Width           =   3255
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   4290
            TabIndex        =   44
            Top             =   120
            Width           =   6555
         End
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   4100
         TabIndex        =   20
         Top             =   5850
         Width           =   5010
      End
      Begin VB.Frame Frame3 
         Height          =   5000
         Left            =   4100
         TabIndex        =   10
         Top             =   200
         Width           =   7035
         Begin VB.CommandButton CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3210
            Picture         =   "FrmLivDsn.frx":C817
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   2700
            Width           =   350
         End
         Begin VB.CommandButton CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3570
            Picture         =   "FrmLivDsn.frx":C9E1
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   2700
            Width           =   350
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H80000018&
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
            Left            =   250
            Sorted          =   -1  'True
            TabIndex        =   16
            Top             =   3350
            Width           =   6550
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2160
            Left            =   250
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   450
            Width           =   6550
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   250
            TabIndex        =   15
            Top             =   3100
            Width           =   6550
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   250
            TabIndex        =   11
            Top             =   200
            Width           =   6550
         End
      End
      Begin VB.Frame Frame2 
         Height          =   4290
         Left            =   400
         TabIndex        =   1
         Top             =   200
         Width           =   3410
         Begin VB.Frame Frame5 
            Height          =   2895
            Left            =   60
            TabIndex        =   2
            Top             =   1320
            Width           =   3285
            Begin VB.CheckBox ChkArq 
               Caption         =   "80-Dipam"
               ForeColor       =   &H008080FF&
               Height          =   210
               Index           =   80
               Left            =   50
               TabIndex        =   22
               Top             =   2600
               Width           =   3200
            End
            Begin VB.CheckBox ChkArq 
               Caption         =   "76-ZFM/ALC (Área de Livre Comércio)"
               Height          =   210
               Index           =   76
               Left            =   50
               TabIndex        =   23
               Top             =   2300
               Value           =   1  'Checked
               Width           =   3200
            End
            Begin VB.CheckBox ChkArq 
               Caption         =   "75-Detalhes Interestaduais de Saidas"
               Height          =   210
               Index           =   75
               Left            =   50
               TabIndex        =   9
               Top             =   2000
               Value           =   1  'Checked
               Width           =   3200
            End
            Begin VB.CheckBox ChkArq 
               Caption         =   "70-Detalhes de Saidas"
               Height          =   210
               Index           =   70
               Left            =   50
               TabIndex        =   8
               Top             =   1700
               Value           =   1  'Checked
               Width           =   3200
            End
            Begin VB.CheckBox ChkArq 
               Caption         =   "65-Detalhes Interestaduais de Entradas"
               Height          =   210
               Index           =   65
               Left            =   50
               TabIndex        =   7
               Top             =   1400
               Value           =   1  'Checked
               Width           =   3200
            End
            Begin VB.CheckBox ChkArq 
               Caption         =   "60-Detalhes Entradas"
               Height          =   210
               Index           =   60
               Left            =   50
               TabIndex        =   6
               Top             =   1100
               Value           =   1  'Checked
               Width           =   3200
            End
            Begin VB.CheckBox ChkArq 
               Caption         =   "58- Detalhamento Mensal"
               ForeColor       =   &H000000FF&
               Height          =   210
               Index           =   58
               Left            =   50
               TabIndex        =   5
               Top             =   800
               Value           =   1  'Checked
               Width           =   3200
            End
            Begin VB.CheckBox ChkArq 
               Caption         =   "55-Cabeçalho"
               ForeColor       =   &H000000FF&
               Height          =   210
               Index           =   55
               Left            =   50
               TabIndex        =   4
               Top             =   500
               Value           =   1  'Checked
               Width           =   3200
            End
            Begin VB.CheckBox ChkArq 
               Caption         =   "01-Mestre do Estabelecimento"
               ForeColor       =   &H000000FF&
               Height          =   210
               Index           =   1
               Left            =   50
               TabIndex        =   3
               Top             =   200
               Value           =   1  'Checked
               Width           =   3200
            End
         End
         Begin VB.Image Image1 
            Height          =   1125
            Left            =   60
            Picture         =   "FrmLivDsn.frx":CBAB
            Stretch         =   -1  'True
            Top             =   240
            Width           =   3255
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   11010
         Top             =   330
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
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   600
         Left            =   9390
         TabIndex        =   21
         ToolTipText     =   "Sair"
         Top             =   5640
         Width           =   1755
         _Version        =   65536
         _ExtentX        =   3096
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDsn.frx":159FF
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   840
         Left            =   400
         TabIndex        =   18
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5400
         Width           =   3410
         _Version        =   65536
         _ExtentX        =   6015
         _ExtentY        =   1482
         _StockProps     =   78
         Caption         =   "&Gerar"
         Outline         =   0   'False
         Picture         =   "FrmLivDsn.frx":15D19
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   4100
         Top             =   5250
         Visible         =   0   'False
         Width           =   7050
         _ExtentX        =   12435
         _ExtentY        =   503
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   192
         Picture         =   "FrmLivDsn.frx":16033
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSCommand CmdAliquotas 
         Height          =   840
         Left            =   390
         TabIndex        =   17
         ToolTipText     =   "Cadastro Mensal de Aliquotas de Faturamento"
         Top             =   4500
         Width           =   3405
         _Version        =   65536
         _ExtentX        =   6015
         _ExtentY        =   1482
         _StockProps     =   78
         Caption         =   "&Cadastro de Aliquotas"
         Outline         =   0   'False
         Picture         =   "FrmLivDsn.frx":1604F
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   210
         Left            =   4100
         TabIndex        =   19
         Top             =   5640
         Width           =   1545
      End
   End
End
Attribute VB_Name = "FrmLivDsn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim TblConsEmpresa As Recordset
Dim TblConsLivEmpresa As Recordset
Dim TblConsEmpresaCep As Recordset
Dim Titulo As String
Dim Sort As String
Dim Seq60!
Dim Seq65!
Dim Seq70!
Dim Seq75!
Dim Seq76!
Dim Seq80!
Dim EmpresaBasica As String
'************************************************* ITEM *************************************************************************
Dim ColunaItemSel As String
Dim WithEvents TblGridLivDsn As Recordset
Attribute TblGridLivDsn.VB_VarHelpID = -1
'************************************************* TABINDEX *********************************************************************
' FraItemPrincipal  = 0
' FraItem           = 1
' FraItemBotao      = 2
' ScrollItem        = 3
' CmdItem(0)        = 4
' CmdItem(1)        = 5
' FraItemBase       = 6
' FraItemNavega     = 7
' DBGridItem        = 8
' FraItemDados      = 9
' TxtGridItem(0)    = 10 ....
' CmdItemFirst      = 1000
' CmdItemPrevious   = 1000
' CmdItemNext       = 1000
' CmdItemLast       = 1000
'********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6780
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Termometro.Visible = False
    '****************************************************************************************************************************
    FraDsn.Top = 150
    FraDsn.Left = 200
    FraDsn.Visible = False
    '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario"
    End If
    '****************************************************************************************************************************
    Me.Show
    EE = TblWorkEmp("Empresa")
    TxtRegInicial = EE + "000001"
    TxtRegFinal = EE + "999999"
    '****************************************************************************************************************************
    TxtArquivo = UCase("F:\DSN\DSN" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".Txt")
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    ListaEmp.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmp.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        If TblCons("Codigo") <> TblWorkEmp("Empresa") Then
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        Else
            ListaEmpresaSelecionado.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '********************************************* ITEM *************************************************************************
    Set TblGridLivDsn = New Recordset
    '****************************************************************************************************************************
    PosicionarGrid
    Me.Show
    Exit Sub
1000
    Close
    Kill Arq
    Unload Me
End Sub
Private Sub ChkArq_Click(Index As Integer)
    If Index = 65 Then ChkArq(60).Value = 1
    If Index = 75 Then ChkArq(70).Value = 1
    If Index = 76 Then ChkArq(70).Value = 1: ChkArq(75).Value = 1
End Sub
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
End Sub
Private Sub ListaEmpresa_DblClick()
    Index = ListaEmpresa.ListIndex
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    On Error Resume Next
    ListaEmpresa.TopIndex = Index
    ListaEmpresa.ListIndex = Index
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub CmdImpOk_Click()
    If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
    If ListaEmpresaSelecionado.ListCount = 0 Then ListaEmpresa.SetFocus: Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    GerarRegistros
    '****************************************************************************************************************************
    '********************************************* EMPRESA **********************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblConsEmpresa("Cep"))
    Set TblConsEmpresaCep = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '********************************************* REGISTRO TIPO 01 *************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 01 "
    '****************************************************************************************************************************
    Open "C:\Linner\ARQUIVO.001" For Output As #1
    Print #1, "01";                                                                                                              '001/002  TIPO 01
    Print #1, "02";                                                                                                              '003/004  TIPO DOCUMENTO - FIXO
    Print #1, Format(Date, "YYYYMMDD");                                                                                          '005/012  DATA GERAÇÃO
    Print #1, PFormat(Time, "######");                                                                                           '013/017  HORA GERAÇÃO
    Print #1, "0000";                                                                                                            '018/021  VERSAO
    Print #1, "0300";                                                                                                            '022/025  VERSAO LAY OUT
    Print #1, PFormat(1, "{####}")                                                                                               '026/029  REGISTROS 55
    Close #1
    '****************************************************************************************************************************
    '********************************************* REGISTRO TIPO 55 *************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 55 "
    '****************************************************************************************************************************
    Open "C:\Linner\ARQUIVO.055" For Output As #55
    Print #55, "55";                                                                                                              '001/002  TIPO 55
    Print #55, PFormat(TblConsEmpresa("Ie"), "{############}");                                                                   '003/014  IE
    Print #55, PFormat(TblConsEmpresa("Cnpj"), "{##############}");                                                               '015/029  CNPJ
    Print #55, String(7, "0");                                                                                                    '030/036  CNAE
    Print #55, Format(TblWorkEmp("Data"), "YYYY");                                                                                '036/039  ANO BASE
    For Mes = 1 To 12
       If MVal(Format(TblWorkEmp("Data"), "MM")) = Mes Then
          Print #55, "4";                                                                                                         '040/051  SUMARIO
       Else
          Print #55, "0";
       End If
    Next Mes
    Print #55, "1";                                                                                                               '052/052  DE ACORDO
    Print #55, "01";                                                                                                              '053/054  NORMAL
    Print #55, "1";                                                                                                               '055/055  TRANSMITIDO
    Print #55, PFormat(TblConsEmpresa("Cnpj"), "{##############}");                                                               '056/067  CNPJ RESPONSÁVEL
    Print #55, "0";                                                                                                               '067/067  FIXO - GERADO
    Print #55, String(32, "0");                                                                                                   '068/099  CHAVE INTERNA
    Print #55, PFormat(1, "{####}");                                                                                              '100/103  REGISTROS 58
    Print #55, PFormat(Seq80!, "{####}")                                                                                          '104/107  REGISTROS 80
    Close #55
    '****************************************************************************************************************************
    '********************************************* REGISTRO TIPO 58 *************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Processando : REGISTRO 58 "
    '****************************************************************************************************************************
    Open "C:\Linner\ARQUIVO.058" For Output As #58
    Print #58, "58";                                                                                                              '001/002  TIPO 55
    Print #58, Format(TblWorkEmp("Data"), "MM");                                                                                  '003/004  MES BASE
    Print #58, "09";                                                                                                              '005/006  REGIME TRIBUTARIO
    Print #58, "1";                                                                                                               '007/007  COM MOVIMENTO
    Print #58, PFormat(Seq60, "{####}");                                                                                          '008/011  REGISTROS 60
    Print #58, PFormat(Seq70, "{####}");                                                                                          '012/015  REGISTROS 70
    Print #58, String(4, "0")                                                                                                     '016/019  FIXO
    Close #58
    '****************************************************************************************************************************
    '************************************************************************************************************************
    Close
    '************************************************************************************************************************
    Open TxtArquivo For Output As #1
    '************************************************************************************************************************
    For AA = 1 To 9
        If AA = 1 Then Arq = "C:\Linner\ARQUIVO.001"
        If AA = 2 Then Arq = "C:\Linner\ARQUIVO.055"
        If AA = 3 Then Arq = "C:\Linner\ARQUIVO.058"
        If AA = 4 And Seq60! > 0 Then Arq = "C:\Linner\ARQUIVO.060"
        If AA = 5 And Seq65! > 0 Then Arq = "C:\Linner\ARQUIVO.065"
        If AA = 6 And Seq70! > 0 Then Arq = "C:\Linner\ARQUIVO.070"
        If AA = 7 And Seq75! > 0 Then Arq = "C:\Linner\ARQUIVO.075"
        If AA = 8 And Seq76! > 0 Then Arq = "C:\Linner\ARQUIVO.076"
        If AA = 9 And Seq80! > 0 Then Arq = "C:\Linner\ARQUIVO.080"
        If ArquivExiste(Arq) Then
            Close #99
            '************************************************************************************************************************
            Termometro.Visible = True
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = FileLen(Arq)
            '************************************************************************************************************************

            '****************************************************************************************************************
            Me.Caption = "Processando : GRAVANDO " + Arq
            '****************************************************************************************************************
            Open Arq For Input As #99
            While Not EOF(99)
                Line Input #99, Dados
                If Val(Left(Dados, 2)) > 0 Then
                    Print #1, Dados
                    Termometro.Value = Termometro.Value + Len(Dados)
                End If
            Wend
            Close #99
            Termometro.Value = Termometro.Max
            Kill Arq
        End If
    Next AA
    Close
    Screen.MousePointer = 0
    Me.Caption = Titulo
    RetVal = Shell("NOTEPAD.EXE " + TxtArquivo, vbMaximizedFocus)
End Sub

Private Sub GerarRegistros()
    '********************************************************************************************************************************
    SQL = "SELECT Aliquota FROM LivDsn"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    Set TblConsAliqFat = AbreTabela.SqlSELECT(SQL)
    AliquotaFat = 0
    If Not (TblConsAliqFat.EOF) Then
       AliquotaFat = TblConsAliqFat("Aliquota")
    End If
    Set TblConsAliqFat = Nothing
    '********************************************************************************************************************************
    Seq60! = 0
    Seq65! = 0
    Seq70! = 0
    Seq75! = 0
    Seq76! = 0
    Seq80! = 0
    '********************************************************************************************************************************
    If ChkArq(65).Value = 1 Then
        '****************************************************************************************************************************
        '********************************************* REGISTRO TIPO 65 *************************************************************
        '****************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 65 "
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " C.UF AS UF," + Chr(13)
        SQL = SQL + " SUM(G.ValorContabil) AS ValorContabil," + Chr(13)
        SQL = SQL + " SUM(G.BaseIcms) AS BaseCalculo," + Chr(13)
        SQL = SQL + " SUM(G.Icms) AS ImpostoDestacado," + Chr(13)
        SQL = SQL + " SUM(G.SegFrete + G.DespAces) AS OutrosValores," + Chr(13)
        SQL = SQL + " SUM(G.IcmsSt) AS OutrosProdutos" + Chr(13)
        SQL = SQL + " FROM EstGems G,CadFornecedor F,Cep C" + Chr(13)
        SQL = SQL + " WHERE G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   G.Data BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
        SQL = SQL + " AND   G.Cfop BETWEEN " + MSqlStr("200") + " AND " + MSqlStr("299") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "G.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY C.UF"
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        Set TblConsGems = AbreTabela.SqlSELECT(SQL)
        Open "C:\Linner\ARQUIVO.065" For Output As #65
        If Not (TblConsGems.EOF) Then
           TblConsGems.MoveFirst
           While Not (TblConsGems.EOF)
                '****************************************************************************************************************************
                '********************************************* REGISTRO TIPO 65 *************************************************************
                '****************************************************************************************************************************
                Me.Caption = "Processando : REGISTRO 65 "
                '****************************************************************************************************************************
                Print #65, "65";                                                                                                              '001/002  TIPO 60
                Print #65, Vinculo_Cod_UF(TblConsGems("UF"));                                                                                 '003/004  UF
                Print #65, PFormat(TblConsGems("ValorContabil") * 100, "{###############}");                                                  '005/019  VALORCONTABIL
                Print #65, PFormat(TblConsGems("BaseCalculo") * 100, "{###############}");                                                    '020/034  BASECALCULO
                Print #65, PFormat(TblConsGems("ImpostoDestacado") * 100, "{###############}");                                               '035/049  ImpostoDESTACADO
                Print #65, PFormat(TblConsGems("OutrosValores") * 100, "{###############}");                                                  '050/064  OUTROSVALORES
                Print #65, PFormat(0, "{###############}");                                                                                   '065/079  PETROLEO
                Print #65, PFormat(TblConsGems("OutrosProdutos") * 100, "{###############}")                                                  '080/094  OUTROSPRODUTOS
                TblConsGems.MoveNext
                '****************************************************************************************************************************
                Seq65! = Seq65! + 1
                '****************************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
           Wend
        End If
        Set TblConsGems = Nothing
        Close #65
        Sort = "F:\UTIL\SORTCOM I 500 CR-DELIM;S C:\LINNER\ARQUIVO.065;O C:\LINNER\ARQUIVO.065;K 1,4 ;PR0;G"
        RetVal = MShell(Sort, False)
    End If
    '********************************************************************************************************************************
    If ChkArq(60).Value = 1 Then
        '****************************************************************************************************************************
        '********************************************* REGISTRO TIPO 60 *************************************************************
        '****************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 60 "
        '****************************************************************************************************************************
        SQL = " SELECT SUM(ValorContabil) AS VrEstadual FROM EstGems" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   TipoGems = " + MSqlStr("1") + Chr(13)
        SQL = SQL + " AND   Cfop BETWEEN " + MSqlStr("100") + " AND " + MSqlStr("199") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "EstGems.Empresa") + Chr(13)
        Set TblConsGems = AbreTabela.SqlSELECT(SQL)
        VrEstadual = TblConsGems("VrEstadual")
        Set TblConsGems = Nothing
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " SUM(ValorContabil) AS VrInterEstadual," + Chr(13)
        SQL = SQL + " SUM(IcmsDevido) AS VrImpostoDevido" + Chr(13)
        SQL = SQL + " FROM EstGems" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   TipoGems = " + MSqlStr("1") + Chr(13)
        SQL = SQL + " AND   Cfop BETWEEN " + MSqlStr("200") + " AND " + MSqlStr("299") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "EstGems.Empresa") + Chr(13)
        Set TblConsGems = AbreTabela.SqlSELECT(SQL)
        VrInterEstadual = TblConsGems("VrInterEstadual")
        VrImpostoDevido = TblConsGems("VrImpostoDevido")
        Set TblConsGems = Nothing
        '****************************************************************************************************************************
        '********************************************* REGISTRO TIPO 60 *************************************************************
        '****************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 60 "
        '****************************************************************************************************************************
        Open "C:\Linner\ARQUIVO.060" For Output As #60
        Print #60, "60";                                                                                                              '001/002  TIPO 60
        Print #60, PFormat(VrEstadual * 100, "{###############}");                                                                    '003/017  VRESTADUAL
        Print #60, PFormat(VrInterEstadual * 100, "{###############}");                                                               '008/032  VRINTERESTADUAL
        Print #60, PFormat(VrImpostoDevido * 100, "{###############}");                                                               '033/047  VRImpostoDEVIDO
        Print #60, PFormat(Seq65, "{####}")                                                                                           '048/051  REGISTROS 65
        Seq60! = Seq60! + 1
        Close #60
    End If
    '********************************************************************************************************************************
    If ChkArq(76).Value = 1 Then
        '****************************************************************************************************************************
        '********************************************* REGISTRO TIPO 76 *************************************************************
        '****************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 76 "
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " P.Registro AS Registro," + Chr(13)
        SQL = SQL + " P.Nota AS Nota," + Chr(13)
        SQL = SQL + " P.DataPedido AS Data," + Chr(13)
        SQL = SQL + " P.ValorContabil AS ValorContabil," + Chr(13)
        SQL = SQL + " D.CnpjCpf AS CnpjCpf," + Chr(13)
        SQL = SQL + " M.Codigo AS CodMunicipio," + Chr(13)
        SQL = SQL + " C.UF AS UF" + Chr(13)
        SQL = SQL + " FROM VendaPedido P," + TabelaDestinatario + " D,Cep C,CadMunicipio M" + Chr(13)
        SQL = SQL + " WHERE P.Destinatario  = D.Codigo" + Chr(13)
        SQL = SQL + " AND   D.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   C.Nome = M.Nome" + Chr(13)
        SQL = SQL + " AND   C.Uf = M.Uf" + Chr(13)
        SQL = SQL + " AND   P.DataPedido BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   P.EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + " AND   P.EmitidoOK IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   P.CanceladoOK IS NULL" + Chr(13)
        SQL = SQL + " AND   P.Cfop BETWEEN " + MSqlStr("6000") + " AND " + MSqlStr("699") + Chr(13)
        SQL = SQL + " AND   M.Codigo IN ('00001','00105','00107','00255','00307','00605','00615','09841','09843','09847','99998','00301','99999')" + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "P.Empresa") + Chr(13)
        SQL = SQL + " ORDER BY P.DataPedido,P.Registro"
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
        Open "C:\Linner\ARQUIVO.076" For Output As #76
        If Not (TblConsPedido.EOF) Then
           TblConsPedido.MoveFirst
           While Not (TblConsPedido.EOF)
                '****************************************************************************************************************************
                '********************************************* REGISTRO TIPO 76 *************************************************************
                '****************************************************************************************************************************
                Me.Caption = "Processando : REGISTRO 76 "
                '****************************************************************************************************************************
                Print #76, "76";                                                                                                              '001/002  TIPO 70
                Print #76, TblConsPedido("Nota");                                                                                             '003/008  NUM.NF
                Print #76, Format(TblConsPedido("Nota"), "YYYYMMDD");                                                                         '009/016  DATA
                Print #76, PFormat(TblConsPedido("ValorContabil") * 100, "{###############}");                                                '017/031  VALORCONTABIL
                Print #76, PFormat(TblConsPedido("CnpjCpf"), "{##############}");                                                             '032/045  CNPJCPF
                Print #76, TblConsPedido("CodMunicipio")                                                                                      '046/050  CodMunicipio
                TblConsPedido.MoveNext
                '****************************************************************************************************************************
                Seq76! = Seq76! + 1
                '****************************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
           Wend
        End If
        Set TblConsPedido = Nothing
        Close #76
    End If
    If ChkArq(75).Value = 1 Then
        '****************************************************************************************************************************
        '********************************************* REGISTRO TIPO 75 *************************************************************
        '****************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 75 "
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " C.UF AS UF," + Chr(13)
        SQL = SQL + " SUM(P.ValorContabil) AS ValorContabilContribuinte," + Chr(13)
    '   SQL = SQL + " SUM(DECODE(D.FisJur,'J',P.ValorContabil,0)) AS ValorContabilContribuinte," + Chr(13)
        SQL = SQL + " SUM(DECODE(D.FisJur,'J',P.BaseIcms,0)) AS ValorBaseIcmsContribuinte," + Chr(13)
    '   SQL = SQL + " SUM(DECODE(D.FisJur,'F',P.ValorContabil,0)) AS ValorContabilNaoContribuinte," + Chr(13)
        SQL = SQL + " SUM(P.ValorContabil) AS ValorContabilNaoContribuinte," + Chr(13)
        SQL = SQL + " SUM(DECODE(D.FisJur,'F',P.BaseIcms,0)) AS ValorBaseIcmsNaoContribuinte," + Chr(13)
        SQL = SQL + " SUM(P.ValorContabil) * " + MSqlNum(AliquotaFat) + " AS ImpostoDestacado," + Chr(13)
        SQL = SQL + " SUM(P.SegFrete + P.DespAces) AS OutrosValores," + Chr(13)
        SQL = SQL + " SUM(P.IcmsSt) AS IcmsSt" + Chr(13)
        SQL = SQL + " FROM VendaPedido P," + TabelaDestinatario + " D,Cep C" + Chr(13)
        SQL = SQL + " WHERE P.Destinatario  = D.Codigo" + Chr(13)
        SQL = SQL + " AND   D.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   P.DataPedido BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   P.EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + " AND   P.EmitidoOK IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   P.CanceladoOK IS NULL" + Chr(13)
        SQL = SQL + " AND   P.Cfop BETWEEN " + MSqlStr("6000") + " AND " + MSqlStr("699") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "P.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY C.UF"
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
        Open "C:\Linner\ARQUIVO.075" For Output As #75
        If Not (TblConsPedido.EOF) Then
           TblConsPedido.MoveFirst
           While Not (TblConsPedido.EOF)
                '****************************************************************************************************************************
                '********************************************* REGISTRO TIPO 75 *************************************************************
                '****************************************************************************************************************************
                Me.Caption = "Processando : REGISTRO 75 "
                '****************************************************************************************************************************
                Print #75, "75";                                                                                                              '001/002  TIPO 75
                Print #75, Vinculo_Cod_UF(TblConsPedido("UF"));                                                                               '003/004  UF
                Print #75, PFormat(TblConsPedido("ValorContabilContribuinte") * 100, "{###############}");                                    '005/019  VALORCONTABILCONTRIBUINTE
                Print #75, PFormat(TblConsPedido("ValorBaseIcmsContribuinte") * 100, "{###############}");                                    '020/034  VALORBASEICMSCONTRIBUINTE
                Print #75, PFormat(TblConsPedido("ValorContabilNaoContribuinte") * 100, "{###############}");                                 '035/049  VALORCONTABILNAOCONTRIBUINTE
                Print #75, PFormat(TblConsPedido("ValorBaseIcmsNaoContribuinte") * 100, "{###############}");                                 '050/064  VALORBASEICMSNAOCONTRIBUINTE
                Print #75, PFormat(TblConsPedido("ImpostoDestacado") * 100, "{###############}");                                             '065/079  ImpostoDESTACADO
                Print #75, PFormat(TblConsPedido("OutrosValores") * 100, "{###############}");                                                '080/094  OUTROSVALORES
                Print #75, PFormat(TblConsPedido("IcmsSt") * 100, "{###############}");                                                       '095/109  ICMSST
                Print #75, PFormat(Seq76, "{####}")                                                                                           '110/113  REGISTROS 76
                TblConsPedido.MoveNext
                '****************************************************************************************************************************
                Seq75! = Seq75! + 1
                '****************************************************************************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
           Wend
        End If
        Set TblConsPedido = Nothing
        Close #75
        Sort = "F:\UTIL\SORTCOM I 500 CR-DELIM;S C:\LINNER\ARQUIVO.075;O C:\LINNER\ARQUIVO.075;K 1,4 ;PR0;G"
        RetVal = MShell(Sort, False)
    End If
    If ChkArq(70).Value = 1 Then
        '****************************************************************************************************************************
        '********************************************* REGISTRO TIPO 70 *************************************************************
        '****************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 70 "
        '****************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " SUM(ValorContabil) AS VrEstadual," + Chr(13)
        SQL = SQL + " SUM(ValorContabil) * " + MSqlNum(AliquotaFat) + " / 100 AS VrImpostoDevido" + Chr(13)
        SQL = SQL + " FROM VendaPedido" + Chr(13)
        SQL = SQL + " WHERE DataPedido BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + " AND   EmitidoOK IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   CanceladoOK IS NULL" + Chr(13)
        SQL = SQL + " AND   Cfop BETWEEN " + MSqlStr("5000") + " AND " + MSqlStr("5999") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "VendaPedido.Empresa") + Chr(13)
        Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
        VrEstadual = TblConsPedido("VrEstadual")
        VrImpostoDevido = Round(TblConsPedido("VrImpostoDevido"), 2)
        Set TblConsPedido = Nothing
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " SUM(ValorContabil) AS VrInterEstadual," + Chr(13)
        SQL = SQL + " SUM(ValorContabil) * " + MSqlNum(AliquotaFat) + " / 100 AS VrImpostoDevido" + Chr(13)
        SQL = SQL + " FROM VendaPedido" + Chr(13)
        SQL = SQL + " WHERE DataPedido BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + " AND   EmitidoOK IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   CanceladoOK IS NULL" + Chr(13)
        SQL = SQL + " AND   Cfop BETWEEN " + MSqlStr("6000") + " AND " + MSqlStr("6999") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "VendaPedido.Empresa") + Chr(13)
        Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
        VrInterEstadual = TblConsPedido("VrInterEstadual")
        VrImpostoDevido = VrImpostoDevido + Round(TblConsPedido("VrImpostoDevido"), 2)
        Set TblConsPedido = Nothing
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " SUM(F.IcmsIsento) AS VrNaoTribEstadual," + Chr(13)
        SQL = SQL + " SUM(F.IcmsSt) AS VrImpostoST" + Chr(13)
        SQL = SQL + " FROM VendaPedido P,VendaPedidoFiscais F" + Chr(13)
        SQL = SQL + " WHERE P.Registro = F.Registro" + Chr(13)
        SQL = SQL + " AND   P.DataPedido BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   P.EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + " AND   P.EmitidoOK IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   P.CanceladoOK IS NULL" + Chr(13)
        SQL = SQL + " AND   P.Cfop BETWEEN " + MSqlStr("5000") + " AND " + MSqlStr("5999") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "P.Empresa") + Chr(13)
        Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
        VrNaoTribEstadual = TblConsPedido("VrNaoTribEstadual")
        VrImpostoST = TblConsPedido("VrImpostoST")
        Set TblConsPedido = Nothing
        '****************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " SUM(F.IcmsIsento) AS VrNaoTribInterEstadual" + Chr(13)
        SQL = SQL + " FROM VendaPedido P,VendaPedidoFiscais F" + Chr(13)
        SQL = SQL + " WHERE P.Registro = F.Registro" + Chr(13)
        SQL = SQL + " AND   P.DataPedido BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   P.EntSai = " + MSqlStr("S") + Chr(13)
        SQL = SQL + " AND   P.EmitidoOK IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   P.CanceladoOK IS NULL" + Chr(13)
        SQL = SQL + " AND   P.Cfop BETWEEN " + MSqlStr("6000") + " AND " + MSqlStr("6999") + Chr(13)
        SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "P.Empresa") + Chr(13)
        Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
        VrNaoTribInterEstadual = TblConsPedido("VrNaoTribInterEstadual")
        Set TblConsPedido = Nothing
        '****************************************************************************************************************************
        '********************************************* REGISTRO TIPO 70 *************************************************************
        '****************************************************************************************************************************
        Me.Caption = "Processando : REGISTRO 70 "
        '****************************************************************************************************************************
        Open "C:\Linner\ARQUIVO.070" For Output As #70
        Print #70, "70";                                                                                                              '001/002  TIPO 70
        Print #70, PFormat(VrEstadual * 100, "{###############}");                                                                    '003/017  VRESTADUAL
        Print #70, PFormat(VrInterEstadual * 100, "{###############}");                                                               '018/032  VRINTERESTADUAL
        Print #70, PFormat(VrImpostoDevido * 100, "{###############}");                                                               '033/047  VRImpostoDEVIDO
        Print #70, PFormat(VrNaoTribEstadual * 100, "{###############}");                                                             '048/062  VRNAOTRIBESTADUAL
        Print #70, PFormat(VrNaoTribInterEstadual * 100, "{###############}");                                                        '063/077  VRNAOTRIBINTERESTADUAL
        Print #70, PFormat(0, "{###############}");                                                                                   '078/092  EXPORTACAO
        Print #70, PFormat(VrImpostoST * 100, "{###############}");                                                                   '093/107  VRImpostoST
        Print #70, PFormat(Seq75, "{####}")                                                                                           '108/111  REGISTROS 75
        Seq70! = Seq70! + 1
        Close #70
    End If
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
'****************************************************************************************************************************
'********************************************* ITEM *************************************************************************
'****************************************************************************************************************************
Private Sub CmdAliquotas_Click()
    FraDsn.Visible = True
       For A = 0 To 1
        TxtGridItem(A) = ""
    Next A
End Sub
Private Sub ListaEmp_DblClick()
    EmpresaBasica = Left(ListaEmp.List(ListaEmp.ListIndex), 2)
    Ler_Tabela
    TxtGridItem(0).SetFocus
End Sub
Private Sub Ler_Tabela()
    DisplayItem
End Sub
Private Sub Limpa_Campos()
    '********************************************* ITEM *************************************************************************
    ScrollItem = 0
    For A = 0 To 1
        TxtGridItem(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivDsn.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivDsn.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivDsn
    '****************************************************************************************************************************
End Sub
Private Sub PosicionarGrid()
    '********************************************* ITEM *************************************************************************
    PosL = 400
    ScrollItem.Min = 0
    ScrollItem.Value = 0
    ScrollItem.Max = 0
    For A = 0 To 1
        TxtGridItem(A).Alignment = DBGridItem.Columns(A).Alignment
        TxtGridItem(A).Top = 0
        TxtGridItem(A).Left = PosL
        TxtGridItem(A).Width = DBGridItem.Columns(A).Width
        ScrollItem.Max = ScrollItem.Max + DBGridItem.Columns(A).Width
        PosL = PosL + DBGridItem.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraItemPrincipal.Caption = ""
    FraItem.Caption = ""
    FraItemBase.Caption = ""
    FraItemNavega.Caption = ""
    FraItemDados.Caption = ""
    FraItemBase.BorderStyle = 0
    FraItemNavega.BorderStyle = 0
    FraItemDados.BorderStyle = 0
    FraItemBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridItem.Left = 100
    DBGridItem.Top = 50
    DBGridItem.Height = 1500
    DBGridItem.Width = PosL
    '****************************************************************************************************************************
    FraItem.Left = 100
    FraItem.Top = 150
    FraItem.Height = 2800
    FraItem.Width = 10300
    '****************************************************************************************************************************
    FraItemBase.Left = 700
    FraItemBase.Top = 120
    FraItemBase.Height = 2100
    FraItemBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraItemNavega.Left = 0
    FraItemNavega.Top = 0
    FraItemNavega.Height = 1550
    FraItemNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraItemDados.Left = 0
    FraItemDados.Top = 1600
    FraItemDados.Height = 500
    FraItemDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraItemBotao.Left = 1000
    FraItemBotao.Top = 2300
    FraItemBotao.Height = 400
    FraItemBotao.Width = 1300
    '****************************************************************************************************************************
    CmdItemFirst.Left = 100
    CmdItemFirst.Top = 500
    CmdItemFirst.Height = 300
    CmdItemFirst.Width = 300
    '****************************************************************************************************************************
    CmdItemPrevious.Left = 100
    CmdItemPrevious.Top = 800
    CmdItemPrevious.Height = 300
    CmdItemPrevious.Width = 300
    '****************************************************************************************************************************
    CmdItemNext.Left = 100
    CmdItemNext.Top = 1100
    CmdItemNext.Height = 300
    CmdItemNext.Width = 300
    '****************************************************************************************************************************
    CmdItemLast.Left = 100
    CmdItemLast.Top = 1400
    CmdItemLast.Height = 300
    CmdItemLast.Width = 300
    '****************************************************************************************************************************
    CmdItemScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollItem_Change()
    '********************************************* ITEM *************************************************************************
    FraItemNavega.Left = -ScrollItem.Value
    FraItemDados.Left = -ScrollItem.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraItemDados.Enabled = True
    Else
        FraItemDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdItem_Click (0)
        Else
            CmdItem(0).SetFocus
        End If
    End If
End Sub
'********************************************************************************************************************************
'************************************************* ITEM *************************************************************************
'********************************************************************************************************************************
Private Sub CmdItem_GotFocus(Index As Integer)
    ScrollItem.Value = 0
    FraItemNavega.Left = 0
End Sub
Private Sub CmdItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then CmdItem(Index).SetFocus
End Sub
Private Sub CmdItem_Click(Index As Integer)
    If EmpresaBasica = "" Then Exit Sub
    If ColunaItemSel = "" Then ColunaItemSel = "MesAno"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivDsn.MesAno As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivDsn.Aliquota As " + DBGridItem.Columns(1).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  LivDsn"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
        '************************************************************************************************************************
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaItemSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaItemSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",SUBSTR(LivDsn.MesAno,3,2),SUBSTR(LivDsn.MesAno,1,2)"
        Else
            SQL = SQL + " ORDER BY SUBSTR(LivDsn.MesAno,3,2),SUBSTR(LivDsn.MesAno,1,2)"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivDsn.Close
        On Error GoTo 0
        TblGridLivDsn.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridLivDsn
        If Not (TblGridLivDsn.EOF) Then TblGridLivDsn.MoveFirst
        '************************************************************************************************************************
        CmdItemDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridItem(0) = "" Then TxtGridItem(0).SetFocus: Exit Sub
    If TxtGridItem(1) = "" Then TxtGridItem(1).SetFocus: Exit Sub
    '********************************************* GRAVAR ***********************************************************************
    SQL = "DELETE LivDsn " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(TxtGridItem(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivDsn (" + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "MesAno" + ", " + Chr(13)
        SQL = SQL + "Aliquota" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(EmpresaBasica) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(1)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayItem
    '****************************************************************************************************************************
    For A = 0 To 1
        TxtGridItem(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub DisplayItem()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivDsn.MesAno As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivDsn.Aliquota As " + DBGridItem.Columns(1).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  LivDsn" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " ORDER BY SUBSTR(LivDsn.MesAno,3,2),SUBSTR(LivDsn.MesAno,1,2)"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivDsn.Close
    On Error GoTo 0
    TblGridLivDsn.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivDsn
    If Not (TblGridLivDsn.EOF) Then TblGridLivDsn.MoveLast
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    If TblGridLivDsn.RecordCount > 2 Then
        CmdItemScroll.Max = TblGridLivDsn.RecordCount
    Else
        CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridLivDsn.EOF) Then TblGridLivDsn.MoveFirst
    CmdItemFirst.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridLivDsn.BOF Then TblGridLivDsn.MovePrevious
    If DBGridItem.Row < 0 Then TblGridLivDsn.MoveFirst
    CmdItemPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridLivDsn.EOF Then TblGridLivDsn.MoveNext
    If DBGridItem.Row < 0 Then TblGridLivDsn.MoveLast
    CmdItemNext.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridLivDsn.EOF) Then TblGridLivDsn.MoveLast
    CmdItemLast.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivDsn.EOF) Then TblGridLivDsn.MoveFirst
    For A = 1 To CmdItemScroll.Value - 1
        If Not TblGridLivDsn.EOF Then TblGridLivDsn.MoveNext
    Next A
    If DBGridItem.Row < 0 Then TblGridLivDsn.MoveLast
    CmdItemDisp
End Sub
Private Sub CmdItemDisp()
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 1
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 1
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub TxtGridItem_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    TxtGridItem(Index).SelStart = 0
    TxtGridItem(Index).SelLength = Len(TxtGridItem(Index))
    TxtGridItem(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridItem(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollItem.Value = ScrollPosicao
    FraItemNavega.Left = -ScrollItem.Value
End Sub
Private Sub TxtGridItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridItem_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridItem(0) = "" Then CmdSairAliq.SetFocus: Exit Sub
        If Index = 1 Then
            CmdItem(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(1) As String
    Masc(0) = "####"                    'MesAno
    Masc(1) = "9999#.####"              'Aliquota
    TxtGridItem(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridItem(0) = "" And FocoPoint = False Then
        For A = 0 To 1
            TxtGridItem(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridItem(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridItem(Index): Mascara: TxtGridItem(Index) = MascRet
        End If
        If Left(TxtGridItem(0), 2) < "01" Or Left(TxtGridItem(0), 2) > "12" Then
            MsgBox "Mes/Ano Invalido !!!", vbInformation, "Atenção !!!"
            TxtGridItem(Index).SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivDsn.MesAno As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivDsn.Aliquota As " + DBGridItem.Columns(1).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  LivDsn"
            SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
            SQL = SQL + " AND   LivDsn.MesAno = " + MSqlStr(TxtGridItem(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 1
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridItem(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridItem(A): Mascara: TxtGridItem(A) = MascRet
                        End If
                    Else
                        TxtGridItem(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub CmdSairAliq_Click()
    FraDsn.Visible = False
       For A = 0 To 1
        TxtGridItem(A) = ""
    Next A
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

