VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelCstCfop 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Resumo de Entradas e Saidas Cst x Cfop"
   ClientHeight    =   6405
   ClientLeft      =   150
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
   Icon            =   "FrmLivRelCstCfop.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6400
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11289
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.74
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.OptionButton OptEntSai 
         Caption         =   "Entrada e Saída"
         Height          =   210
         Index           =   2
         Left            =   2730
         TabIndex        =   5
         Top             =   3300
         Width           =   1600
      End
      Begin VB.OptionButton OptEntSai 
         Caption         =   "Saída"
         Height          =   210
         Index           =   1
         Left            =   1590
         TabIndex        =   4
         Top             =   3300
         Width           =   1600
      End
      Begin VB.OptionButton OptEntSai 
         Caption         =   "Entrada"
         Height          =   210
         Index           =   0
         Left            =   150
         TabIndex        =   3
         Top             =   3300
         Width           =   1600
      End
      Begin VB.Frame FraData 
         Height          =   1100
         Left            =   100
         TabIndex        =   6
         Top             =   3700
         Width           =   4400
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   10
            Top             =   500
            Width           =   1100
         End
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   8
            Top             =   500
            Width           =   1100
         End
         Begin VB.Label LblDataA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2400
            TabIndex        =   9
            Top             =   500
            Width           =   105
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "Data:"
            Height          =   195
            Left            =   100
            TabIndex        =   7
            Top             =   500
            Width           =   390
         End
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmLivRelCstCfop.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   5880
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmLivRelCstCfop.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmLivRelCstCfop.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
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
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   100
         Top             =   4920
         Visible         =   0   'False
         Width           =   4400
         _ExtentX        =   7752
         _ExtentY        =   450
         BackColor       =   12632256
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmLivRelCstCfop.frx":0EA8
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   2900
         Left            =   100
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   5115
         _StockProps     =   14
         Caption         =   "OPÇÕES DE RELATÓRIOS"
         ForeColor       =   128
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.77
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
            Height          =   2370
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
         TabIndex        =   12
         Top             =   180
         Width           =   6795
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
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   900
            Index           =   4
            Left            =   60
            Style           =   1  'Checkbox
            TabIndex        =   34
            Top             =   5000
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   6375
            Picture         =   "FrmLivRelCstCfop.frx":0EC4
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   4700
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   6045
            Picture         =   "FrmLivRelCstCfop.frx":178E
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   4700
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   5715
            Picture         =   "FrmLivRelCstCfop.frx":2058
            Style           =   1  'Graphical
            TabIndex        =   31
            ToolTipText     =   "Classificar"
            Top             =   4700
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5715
            Picture         =   "FrmLivRelCstCfop.frx":2922
            Style           =   1  'Graphical
            TabIndex        =   25
            ToolTipText     =   "Classificar"
            Top             =   3300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6045
            Picture         =   "FrmLivRelCstCfop.frx":31EC
            Style           =   1  'Graphical
            TabIndex        =   26
            Top             =   3300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6375
            Picture         =   "FrmLivRelCstCfop.frx":3AB6
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   3300
            Width           =   320
         End
         Begin VB.ListBox Lista 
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
            Height          =   1110
            Index           =   3
            Left            =   60
            Style           =   1  'Checkbox
            TabIndex        =   24
            Top             =   3600
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6405
            Picture         =   "FrmLivRelCstCfop.frx":4380
            Style           =   1  'Graphical
            TabIndex        =   22
            ToolTipText     =   "Filtrar"
            Top             =   1700
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmLivRelCstCfop.frx":4C4A
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   1700
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5745
            Picture         =   "FrmLivRelCstCfop.frx":5514
            Style           =   1  'Graphical
            TabIndex        =   20
            ToolTipText     =   "Classificar"
            Top             =   1700
            Width           =   320
         End
         Begin VB.ListBox Lista 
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
            Height          =   1320
            Index           =   2
            Left            =   60
            Style           =   1  'Checkbox
            TabIndex        =   19
            Top             =   2000
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5745
            Picture         =   "FrmLivRelCstCfop.frx":5DDE
            Style           =   1  'Graphical
            TabIndex        =   15
            ToolTipText     =   "Classificar"
            Top             =   100
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6075
            Picture         =   "FrmLivRelCstCfop.frx":66A8
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   100
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   6405
            Picture         =   "FrmLivRelCstCfop.frx":6F72
            Style           =   1  'Graphical
            TabIndex        =   17
            ToolTipText     =   "Filtrar"
            Top             =   100
            Width           =   320
         End
         Begin VB.ListBox Lista 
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
            Height          =   1320
            Index           =   1
            Left            =   60
            Style           =   1  'Checkbox
            TabIndex        =   14
            Top             =   400
            Width           =   6690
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
            Left            =   60
            TabIndex        =   35
            Top             =   4700
            Width           =   5700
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
            Left            =   30
            TabIndex        =   23
            Top             =   3300
            Width           =   5700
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
            Left            =   60
            TabIndex        =   18
            Top             =   1700
            Width           =   5700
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
            TabIndex        =   13
            Top             =   100
            Width           =   5700
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmLivRelCstCfop.frx":783C
            Stretch         =   -1  'True
            Top             =   5880
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivRelCstCfop.frx":8106
            Stretch         =   -1  'True
            Top             =   5880
            Visible         =   0   'False
            Width           =   270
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
            Left            =   60
            TabIndex        =   28
            Top             =   5880
            Width           =   6700
         End
      End
   End
End
Attribute VB_Name = "FrmLivRelCstCfop"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'*********************************************************************************************************************************
Dim ListaClass(6) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(6) As Integer
Dim LstMax As Integer
Dim LstNom(6) As String
Dim LstTam(6) As Integer
Dim Titulo As String
'*********************************************************************************************************************************
Dim SqlFiltro As String
Dim SqlFiltroData As String
'*********************************************************************************************************************************
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    TxtDatMin = MDataPri(TblWorkEmp("Data"))
    TxtDatMax = TblWorkEmp("Data")
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "TipoMovimento":            LstTam(LstMax) = 3
    LstMax = LstMax + 1: LstNom(LstMax) = "Cst":                      LstTam(LstMax) = 3
    LstMax = LstMax + 1: LstNom(LstMax) = "Cfop":                     LstTam(LstMax) = 4
    LstMax = LstMax + 1: LstNom(LstMax) = "Aliquota":                 LstTam(LstMax) = 5
   '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(LstNom(A))
    Next A
    '****************************************************************************************************************************
    LblLista(2).Caption = UCase("Cst")
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub Relatorios()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim ALoop                                                                  As Integer
    Dim BLoop                                                                  As Integer
    Dim LoopOk                                                                 As Boolean
    Dim Rel(99)                                                                As String
    Dim RemMax                                                                 As Integer
    Dim Rpt                                                                    As String
    '****************************************************************************************************************************
    Dim RelTxt                                                                 As String
    Dim RelTxtDat                                                              As String
    '****************************************************************************************************************************
    RemMax = 0
    '****************************************************************************************************************************
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Entradas e Saidas Cst x Cfop            ", 40) + "LivCstCfop.Rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Entradas e Saidas Cfop x Cst            ", 40) + "LivCfopCst.Rpt"
   'RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Entradas e Saidas Cst x Cfop Analitico  ", 40) + "LivCstCfopAn.Rpt"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + DbaRel + ".Txt"
    '****************************************************************************************************************************
    If ArquivExiste(Arq) Then Kill Arq
    '****************************************************************************************************************************
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
        Print #1, Tit
        '************************************************************************************************************************
        For ALoop = 1 To RemMax - 1
            For BLoop = ALoop + 1 To RemMax
                If Rel(ALoop) > Rel(BLoop) Then
                    SWAP Rel(ALoop), Rel(BLoop)
                End If
            Next BLoop
        Next ALoop
        '************************************************************************************************************************
        For ALoop = 1 To RemMax
            Print #1, Rel(ALoop)
        Next ALoop
        Close #1
    Else
        Open Arq For Input As #1
        Line Input #1, WW
        While Not (EOF(1))
            Line Input #1, WW
            WW = Replace(WW, ".RPT", ".rpt")
            WW = Replace(WW, ".Rpt", ".rpt")
            WW = ReplaceAll(WW, ".rpt.rpt", ".rpt")
            WW = Left(WW, 40) + Trim(Mid(WW, 41))
            WW = Trim(WW)
            If Len(WW) > 0 Then
                If InStr(UCase(WW), ".RPT") <> 0 Then
                    WW = Left(WW, Len(WW) - 4)
                End If
                WW = WW + ".rpt"
                LoopOk = False
                For ALoop = 1 To RemMax
                    If Mid(UCase(WW), 41) = Mid(UCase(Rel(ALoop)), 41) Then
                        LoopOk = True
                        Exit For
                    End If
                Next ALoop
                If LoopOk = False Then
                    RemMax = RemMax + 1
                    Rel(RemMax) = WW
                End If
            End If
        Wend
        Close #1
        '************************************************************************************************************************
        Open Arq For Output As #1
        Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
        Print #1, Tit
        '************************************************************************************************************************
        For ALoop = 1 To RemMax - 1
            For BLoop = ALoop + 1 To RemMax
                If Rel(ALoop) > Rel(BLoop) Then
                    SWAP Rel(ALoop), Rel(BLoop)
                End If
            Next BLoop
        Next ALoop
        '************************************************************************************************************************
        For ALoop = 1 To RemMax
            Print #1, Rel(ALoop)
        Next ALoop
        Close #1
    End If
    '****************************************************************************************************************************
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Open Arq For Input As #1
    Line Input #1, WW
    For ALoop = 1 To RemMax
        Line Input #1, WW
        Rpt = CaminhoRelatorio + Mid(WW, 41)
        If ArquivExiste(Rpt) Then
            ListaRelatorio.AddItem (WW)
        End If
    Next ALoop
    Close #1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub OptEntSai_Click(Index As Integer)
     '****************************************************************************************************************************
     LimpaLista (0)
     '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + DbaRel + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Desenvolvimento = False Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
            ListaRelatorio.SetFocus
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    If OptEntSai(0).Value = False _
    And OptEntSai(1).Value = False _
    And OptEntSai(2).Value = False Then
            MsgBox "Selecione uma Opção de Entrada e Saída...", vbExclamation, "Atenção !!!"
            Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivCstCfopTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivCstCfopTmp" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Registro      VARCHAR2(16)," + Chr(13)
    SQL = SQL + " EntSai        VARCHAR2(1) ," + Chr(13)
    SQL = SQL + " TipoMovimento VARCHAR2(3) ," + Chr(13)
    SQL = SQL + " Cst           VARCHAR2(3) ," + Chr(13)
    SQL = SQL + " Cfop          VARCHAR2(4) ," + Chr(13)
    SQL = SQL + " Aliq          VARCHAR2(5) ," + Chr(13)
    SQL = SQL + " Aliquota      NUMBER(10,3)," + Chr(13)
    SQL = SQL + " ValorContabil NUMBER(16,4)," + Chr(13)
    SQL = SQL + " BaseCalculo   NUMBER(16,4)," + Chr(13)
    SQL = SQL + " ValorIcms     NUMBER(16,4) " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivCstCfopTmp_Emp  ON " + "T" + UsuarioCodigo + "_LivCstCfopTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivCstCfopTmp_ES   ON " + "T" + UsuarioCodigo + "_LivCstCfopTmp (EntSai) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivCstCfopTmp_Tip  ON " + "T" + UsuarioCodigo + "_LivCstCfopTmp (TipoMovimento) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivCstCfopTmp_Cst  ON " + "T" + UsuarioCodigo + "_LivCstCfopTmp (Cst) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivCstCfopTmp_Cfop ON " + "T" + UsuarioCodigo + "_LivCstCfopTmp (Cfop) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM  LivCodApuracaoVr" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
    SQL = SQL + " AND   Codigo IN('RJ050008','RO050010')" + Chr(13)
    Set TblConsLivCodApur = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblConsLivCodApur(0) = 0 Then
       RJ050008_RO050010Ok = False
    Else
       RJ050008_RO050010Ok = True
    End If
    Set TblConsLivCodApur = Nothing
    '****************************************************************************************************************************
    If OptEntSai(0).Value = True Or OptEntSai(2).Value = True Then
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivCstCfopTmp" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " G.Empresa                  AS Empresa       ," + Chr(13)
        SQL = SQL + " G.Registro                 AS Registro      ," + Chr(13)
        SQL = SQL + "'E'                         AS EntSai        ," + Chr(13)
        SQL = SQL + " G.TipoMovimento            AS TipoMovimento ," + Chr(13)
        SQL = SQL + " I.Cst                      AS Cst           ," + Chr(13)
        SQL = SQL + " I.Cfop                     AS Cfop          ," + Chr(13)
        If RJ050008_RO050010Ok = True Then
            SQL = SQL + " SUBSTR('00'||TO_CHAR(I.Icms,'FM99d00'),LENGTH('00'||TO_CHAR(I.Icms,'FM99d00'))-4,5) AS Aliq," + Chr(13)
            SQL = SQL + " I.Icms AS Aliquota," + Chr(13)
        Else
            SQL = SQL + " CASE WHEN NVL(I.Fecp,0) = 0 THEN SUBSTR('00'||TO_CHAR(I.Icms,'FM99d00'),LENGTH('00'||TO_CHAR(I.Icms,'FM99d00'))-4,5)" + Chr(13)
            SQL = SQL + "      ELSE SUBSTR('00'||TO_CHAR(I.Icms+2,'FM99d00'),LENGTH('00'||TO_CHAR(I.Icms+2,'FM99d00'))-4,5) END AS Aliq," + Chr(13)
            SQL = SQL + " CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END AS Aliquota," + Chr(13)
        End If
        SQL = SQL + " SUM(I.Total)               AS ValorContabil ," + Chr(13)
        SQL = SQL + " SUM(I.BaseIcms)            AS BaseIcms      ," + Chr(13)
        If RJ050008_RO050010Ok = True Then
            SQL = SQL + " SUM(I.ValorIcms)       AS ValorIcms" + Chr(13)
        Else
            SQL = SQL + " SUM(I.ValorIcms+I.Fecp) AS ValorIcms" + Chr(13)
        End If
        SQL = SQL + " FROM   EstGems         G," + Chr(13)
        SQL = SQL + "        EstGemsItem     I " + Chr(13)
        SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   G.EmpresaEntrada = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND   " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   G.TipoGems IN ('1','2')" + Chr(13)
        SQL = SQL + " AND   G.RegFiscal IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   G.ConferidoOk IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   G.Documento IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   G.DocumentoEspecie NOT IN ('CE','CT')" + Chr(13)
        SQL = SQL + " AND   G.DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE Fiscal IS NOT NULL)" + Chr(13)
        SQL = SQL + " AND   G.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms IS NOT NULL)" + Chr(13)
        SQL = SQL + " AND   G.ChaveNfe IS NOT NULL " + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " G.Empresa         ," + Chr(13)
        SQL = SQL + " G.Registro        ," + Chr(13)
        SQL = SQL + " G.TipoMovimento   ," + Chr(13)
        SQL = SQL + " I.Cst             ," + Chr(13)
        SQL = SQL + " I.Cfop            ," + Chr(13)
        SQL = SQL + " I.Icms            ," + Chr(13)
        SQL = SQL + " NVL(I.Fecp,0)    "
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If OptEntSai(1).Value = True Or OptEntSai(2).Value = True Then
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivCstCfopTmp" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " V.Empresa                  AS Empresa       ," + Chr(13)
        SQL = SQL + " V.Registro                 AS Registro      ," + Chr(13)
        SQL = SQL + "'S'                         AS EntSai        ," + Chr(13)
        SQL = SQL + " V.TipoMovimento            AS TipoMovimento ," + Chr(13)
        SQL = SQL + " I.Cst                      AS Cst           ," + Chr(13)
        SQL = SQL + " I.Cfop                     AS Cfop          ," + Chr(13)
        If RJ050008_RO050010Ok = True Then
            SQL = SQL + " SUBSTR('00'||TO_CHAR(I.Icms,'FM99d00'),LENGTH('00'||TO_CHAR(I.Icms,'FM99d00'))-4,5) AS Aliq," + Chr(13)
            SQL = SQL + " I.Icms AS Aliquota," + Chr(13)
        Else
            SQL = SQL + " CASE WHEN NVL(I.Fecp,0) = 0 THEN SUBSTR('00'||TO_CHAR(I.Icms,'FM99d00'),LENGTH('00'||TO_CHAR(I.Icms,'FM99d00'))-4,5)" + Chr(13)
            SQL = SQL + "      ELSE SUBSTR('00'||TO_CHAR(I.Icms+2,'FM99d00'),LENGTH('00'||TO_CHAR(I.Icms+2,'FM99d00'))-4,5) END  AS Aliq," + Chr(13)
            SQL = SQL + " CASE WHEN NVL(I.Fecp,0) = 0 THEN I.Icms ELSE I.Icms + 2 END AS Aliquota," + Chr(13)
        End If
        SQL = SQL + " SUM(I.Total)               AS ValorContabil ," + Chr(13)
        SQL = SQL + " SUM(I.BaseIcms)            AS BaseIcms      ," + Chr(13)
        If RJ050008_RO050010Ok = True Then
            SQL = SQL + " SUM(I.ValorIcms)       AS ValorIcms" + Chr(13)
        Else
            SQL = SQL + " SUM(I.ValorIcms+I.Fecp) AS ValorIcms" + Chr(13)
        End If
        SQL = SQL + " FROM   VendaPedido     V," + Chr(13)
        SQL = SQL + "        VendaPedidoItem I " + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.DataPedido BETWEEN " + MSqlDat(TxtDatMin) + " AND   " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   V.EntSai IN ('S')" + Chr(13)
        SQL = SQL + " AND   V.Nota IS NOT NULL" + Chr(13)
        SQL = SQL + " AND   V.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + " AND   V.SituacaoDocFiscal NOT IN ('02', '04', '05')" + Chr(13)
        SQL = SQL + " AND   SUBSTR(V.Cfop,2,3) <> '929'" + Chr(13)
        SQL = SQL + " AND   V.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms IS NOT NULL)" + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " V.Empresa         ," + Chr(13)
        SQL = SQL + " V.Registro        ," + Chr(13)
        SQL = SQL + " V.TipoMovimento   ," + Chr(13)
        SQL = SQL + " I.Cst             ," + Chr(13)
        SQL = SQL + " I.Cfop            ," + Chr(13)
        SQL = SQL + " I.Icms            ," + Chr(13)
        SQL = SQL + " I.Fecp             " + Chr(13)
        SQL = SQL + " UNION ALL          " + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " V.Empresa                  AS Empresa       ," + Chr(13)
        SQL = SQL + " V.Registro                 AS Registro      ," + Chr(13)
        SQL = SQL + "'S'                         AS EntSai        ," + Chr(13)
        SQL = SQL + " V.TipoMovimento            AS TipoMovimento ," + Chr(13)
        SQL = SQL + " I.Cst                      AS Cst           ," + Chr(13)
        SQL = SQL + " I.Cfop                     AS Cfop          ," + Chr(13)
        If RJ050008_RO050010Ok = True Then
            SQL = SQL + " SUBSTR('00'||TO_CHAR(I.Aliquota,'FM99d00'),LENGTH('00'||TO_CHAR(I.Aliquota,'FM99d00'))-4,5) AS Aliq," + Chr(13)
            SQL = SQL + " I.Aliquota AS Aliquota," + Chr(13)
        Else
            SQL = SQL + " CASE WHEN NVL(I.Valor_Fcp,0) = 0 THEN SUBSTR('00'||TO_CHAR(I.Aliquota,'FM99d00'),LENGTH('00'||TO_CHAR(I.Aliquota,'FM99d00'))-4,5)" + Chr(13)
            SQL = SQL + "      ELSE SUBSTR('00'||TO_CHAR(I.Aliquota+2,'FM99d00'),LENGTH('00'||TO_CHAR(I.Aliquota+2,'FM99d00'))-4,5) END  AS Aliq," + Chr(13)
            SQL = SQL + " CASE WHEN NVL(I.Valor_Fcp,0) = 0 THEN I.Aliquota ELSE I.Aliquota + 2 END AS Aliquota," + Chr(13)
        End If
        SQL = SQL + " SUM(I.Total)               AS ValorContabil ," + Chr(13)
        SQL = SQL + " SUM(I.BaseIcms)            AS BaseIcms      ," + Chr(13)
        If RJ050008_RO050010Ok = True Then
            SQL = SQL + " SUM(I.ValorIcms) AS ValorIcms" + Chr(13)
        Else
            SQL = SQL + " SUM(I.ValorIcms+I.Valor_Fcp) AS ValorIcms" + Chr(13)
        End If
        SQL = SQL + " FROM   VendaEcf          V," + Chr(13)
        SQL = SQL + "        VendaEcfCupomItem I " + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND   " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   I.Total > 0" + Chr(13)
        SQL = SQL + " GROUP BY " + Chr(13)
        SQL = SQL + " V.Empresa         ," + Chr(13)
        SQL = SQL + " V.Registro        ," + Chr(13)
        SQL = SQL + " V.TipoMovimento   ," + Chr(13)
        SQL = SQL + " I.Cst             ," + Chr(13)
        SQL = SQL + " I.Cfop            ," + Chr(13)
        SQL = SQL + " I.Aliquota        ," + Chr(13)
        SQL = SQL + " I.Valor_Fcp"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CarregaLista (1)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    For ALoopLst = LstMax To 1 Step -1
        If Index = ALoopLst Then Exit For
        Lista(ALoopLst).Clear
        '************************************************************************************************************************
        CmdLista(ALoopLst * 10 + 0).Enabled = False
        '************************************************************************************************************************
        CmdLista(ALoopLst * 10 + 1).Enabled = False
        CmdLista(ALoopLst * 10 + 2).Enabled = False: CmdLista(ALoopLst * 10 + 2).Picture = ImgLista(0).Picture
        CmdLista(ALoopLst * 10 + 3).Enabled = False
        '************************************************************************************************************************
        CmdLista(ALoopLst * 10 + 0).ToolTipText = "Buscar"
        CmdLista(ALoopLst * 10 + 1).ToolTipText = "Classificar"
        CmdLista(ALoopLst * 10 + 2).ToolTipText = "Todos"
        CmdLista(ALoopLst * 10 + 3).ToolTipText = "Filtrar"
        '************************************************************************************************************************
        LblLista(ALoopLst).BackColor = &H8000000F
    Next ALoopLst
        CmdImpOK.Enabled = False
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
    '****************************************************************************************************************************
    LimpaLista (Index)
    '****************************************************************************************************************************
    Dim ALoop As Integer
    '****************************************************************************************************************************
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
    '****************************************************************************************************************************
    If ListaClick = True Then Exit Sub
    On Error Resume Next
    '****************************************************************************************************************************
    For ALoop = Index + 1 To LstMax
        Lista(ALoop).Clear
        LblLista(ALoop).BackColor = &H8000000F
        CmdLista(ALoop * 10 + 0).Enabled = False
        CmdLista(ALoop * 10 + 1).Enabled = False
        CmdLista(ALoop * 10 + 2).Enabled = False
        CmdLista(ALoop * 10 + 3).Enabled = False
    Next ALoop
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************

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
    If Index = LstMax + 1 Then
        CmdImpOK.Enabled = True
        Exit Function
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '****************************************************************************************************************************
    '********************************************* TIPO MOVIMENTO ***************************************************************
    '****************************************************************************************************************************
    If Index = 1 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " P.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM    " + "T" + UsuarioCodigo + "_LivCstCfopTmp S," + Chr(13)
        SQL = SQL + "        CadTipoMovimento P" + Chr(13)
        SQL = SQL + " WHERE  P.Codigo = S.TipoMovimento" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)
        SQL = SQL + " P.Nome" + Chr(13)
        If ListaClass(Index) = False Then
            SQL = SQL + " ORDER BY  P.Codigo"
        Else
            SQL = SQL + " ORDER BY  P.Nome"
        End If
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '********************************************* CST **************************************************************************
    '****************************************************************************************************************************
    If Index = 2 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " UPPER(P.Descricao) AS Nome" + Chr(13)
        SQL = SQL + " FROM    " + "T" + UsuarioCodigo + "_LivCstCfopTmp S," + Chr(13)
        SQL = SQL + "        LivSTributaria P" + Chr(13)
        SQL = SQL + " WHERE  P.Codigo = S.Cst" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "S.TipoMovimento") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)
        SQL = SQL + " UPPER(P.Descricao)" + Chr(13)
        If ListaClass(Index) = False Then
            SQL = SQL + " ORDER BY  P.Codigo"
        Else
            SQL = SQL + " ORDER BY  UPPER(P.Descricao)"
        End If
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '********************************************* CFOP *************************************************************************
    '****************************************************************************************************************************
    If Index = 3 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " P.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM    " + "T" + UsuarioCodigo + "_LivCstCfopTmp S," + Chr(13)
        SQL = SQL + "        LivCfop P" + Chr(13)
        SQL = SQL + " WHERE  P.Codigo = S.Cfop" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "S.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "S.Cst") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)
        SQL = SQL + " P.Nome" + Chr(13)
        If ListaClass(Index) = False Then
            SQL = SQL + " ORDER BY  P.Codigo"
        Else
            SQL = SQL + " ORDER BY  P.Nome"
        End If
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '********************************************* ALIQ *************************************************************************
    '****************************************************************************************************************************
    If Index = 4 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " S.Aliq AS Codigo," + Chr(13)
        SQL = SQL + " NULL   AS Nome" + Chr(13)
        SQL = SQL + " FROM    " + "T" + UsuarioCodigo + "_LivCstCfopTmp S" + Chr(13)
        SQL = SQL + PLstSel("W", Lista(1), LstTam(1), "R", True, "S.TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "S.Cst") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "S.Cfop") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " S.Aliq," + Chr(13)
        SQL = SQL + " S.Aliq" + Chr(13)
        If ListaClass(Index) = False Then
            SQL = SQL + " ORDER BY  S.Aliq"
        Else
            SQL = SQL + " ORDER BY  S.Aliq"
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "" + MNull(TblCons("Nome")) + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(MNull(TblCons("Nome"))) + "" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 0).Enabled = True
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '****************************************************************************************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Function
'*********************************************************************************************************************************
Private Sub CmdImpOK_Click()
    Dim LstSel(99)                                                                  As String
    '*****************************************************************************************************************************
    LblDisp = ""
    '*****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 And Desenvolvimento = False Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '*****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Max = 40
    Termometro.Value = 0
    '*****************************************************************************************************************************
    Me.Caption = "Criando a Tabela Movimento ...": DoEvents
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs AS" + Chr(13)
    SQL = SQL + "  SELECT Codigo AS Empresa ," + Chr(13)
    SQL = SQL + MSqlStr("PERÍODO : " + TxtDatMin + " A " + TxtDatMax) + " AS Periodo" + Chr(13)
    SQL = SQL + " FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 2
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpFiltro" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 2
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpFiltro" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Selecao       VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Filtro1       VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Filtro2       VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Filtro3       VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Filtro4       VARCHAR2(2048) " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 2
    '*****************************************************************************************************************************
    Selecao1 = Left(Trim(UCase(LstNom(1)) + ":" + PLstSel("T", Lista(1), LstTam(1), "R", True)), 2048)
    Selecao2 = Left(Trim(UCase(LstNom(2)) + ":" + PLstSel("T", Lista(2), LstTam(2), "R", True)), 2048)
    Selecao3 = Left(Trim(UCase(LstNom(3)) + ":" + PLstSel("T", Lista(3), LstTam(3), "R", True)), 2048)
    Selecao4 = Left(Trim(UCase(LstNom(4)) + ":" + PLstSel("T", Lista(4), LstTam(4), "R", True)), 2048)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpFiltro" + Chr(13)
    SQL = SQL + "  SELECT Codigo AS Empresa ," + Chr(13)
    If OptEntSai(0).Value = True Then SQL = SQL + " " + MSqlStr("ENTRADAS") + "," + Chr(13)
    If OptEntSai(1).Value = True Then SQL = SQL + " " + MSqlStr("SAÍDAS") + "," + Chr(13)
    If OptEntSai(2).Value = True Then SQL = SQL + " " + MSqlStr("ENTRADAS E SAÍDAS") + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Selecao1) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Selecao2) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Selecao3) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Selecao4) + " " + Chr(13)
    SQL = SQL + " FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 3
    '*****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '*****************************************************************************************************************************
    SQL = "DROP TABLE  " + "T" + UsuarioCodigo + "_LivCstCfopRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 2
    '*****************************************************************************************************************************
    If Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) = "LivCstCfop.Rpt" Or Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) = "LivCfopCst.Rpt" Then
        SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_LivCstCfopRel AS" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " Empresa        ," + Chr(13)
        SQL = SQL + " EntSai         ," + Chr(13)
        SQL = SQL + " Cst            ," + Chr(13)
        SQL = SQL + " Cfop           ," + Chr(13)
        SQL = SQL + " Aliquota       ," + Chr(13)
        SQL = SQL + " SUM(ValorContabil)  AS ValorContabil," + Chr(13)
        SQL = SQL + " SUM(BaseCalculo)  AS BaseCalculo," + Chr(13)
        SQL = SQL + " SUM(ValorIcms)  AS ValorIcms " + Chr(13)
        SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_LivCstCfopTmp" + Chr(13)
        SQL = SQL + PLstSel("W", Lista(1), LstTam(1), "R", True, "TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "Cst") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "Aliq") + Chr(13)
        SQL = SQL + " GROUP BY        " + Chr(13)
        SQL = SQL + " Empresa        ," + Chr(13)
        SQL = SQL + " EntSai         ," + Chr(13)
        SQL = SQL + " Cst            ," + Chr(13)
        SQL = SQL + " Cfop           ," + Chr(13)
        SQL = SQL + " Aliquota        " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    If Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) = "LivCstCfopAn.Rpt" Then
        SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_LivCstCfopRel AS" + Chr(13)
        SQL = SQL + " SELECT * FROM  " + "T" + UsuarioCodigo + "_LivCstCfopTmp" + Chr(13)
        SQL = SQL + PLstSel("W", Lista(1), LstTam(1), "R", True, "TipoMovimento") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "Cst") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "R", True, "Aliq") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 19
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_" + "T" + UsuarioCodigo + "_LivCstCfopRel_Tpm ON  " + "T" + UsuarioCodigo + "_LivCstCfopRel (TipoMovimento) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 2
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_" + "T" + UsuarioCodigo + "_LivCstCfopRel_Cst ON  " + "T" + UsuarioCodigo + "_LivCstCfopRel (Cst) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 2
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_" + "T" + UsuarioCodigo + "_LivCstCfopRel_Cfo ON  " + "T" + UsuarioCodigo + "_LivCstCfopRel (Cfop) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 2
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX IX_" + "T" + UsuarioCodigo + "_LivCstCfopRel_Ali ON  " + "T" + UsuarioCodigo + "_LivCstCfopRel (Aliquota) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 3
    '*****************************************************************************************************************************
    Termometro.Value = 40
    '*****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivCstCfop.rpt") Then
        '************************************************************************************************************************
        Sql_LivCstCfop
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivCfopCst.rpt") Then
        '************************************************************************************************************************
        Sql_LivCfopCst
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivCstCfopAn.rpt") Then
        '************************************************************************************************************************
        Sql_LivCstCfopAn
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivCstCfop()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Empresa," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.EntSai," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cst," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cfop," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Aliquota," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.BaseCalculo," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.ValorIcms," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Selecao," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro1," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro2," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro3," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro4," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome" + Chr(13)
    SQL = SQL + "  FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivCstCfopRel LivCstCfopRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpFiltro WorkEmpFiltro," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivCstCfopRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivCstCfopRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivCstCfopRel.Empresa = WorkEmpFiltro.Empresa" + Chr(13)
    SQL = SQL + " AND   LivCstCfopRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivCstCfopRel.EntSai ASC," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cst ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivCfopCst()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Empresa," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.EntSai," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cst," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cfop," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Aliquota," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.BaseCalculo," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.ValorIcms," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Selecao," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro1," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro2," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro3," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro4," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome" + Chr(13)
    SQL = SQL + "  FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivCstCfopRel LivCstCfopRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpFiltro WorkEmpFiltro," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivCstCfopRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivCstCfopRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivCstCfopRel.Empresa = WorkEmpFiltro.Empresa" + Chr(13)
    SQL = SQL + " AND   LivCstCfopRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivCstCfopRel.EntSai ASC," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cfop ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivCstCfopAn()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Empresa," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Registro," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.EntSai," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.TipoMovimento," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cst," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cfop," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Aliquota," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.BaseCalculo," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.ValorIcms," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Selecao," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro1," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro2," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro3," + Chr(13)
    SQL = SQL + "     WorkEmpFiltro.Filtro4," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome" + Chr(13)
    SQL = SQL + "  FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivCstCfopRel LivCstCfopRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpFiltro WorkEmpFiltro," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivCstCfopRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivCstCfopRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   LivCstCfopRel.Empresa = WorkEmpFiltro.Empresa" + Chr(13)
    SQL = SQL + " AND   LivCstCfopRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivCstCfopRel.EntSai ASC," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cst ASC," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Cfop ASC," + Chr(13)
    SQL = SQL + "     LivCstCfopRel.Aliquota ASC" + Chr(13)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
    TxtDatMin.BackColor = &H80000016
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatMin_LostFocus()
    TxtDatMin.BackColor = &H80000005
    If Len(TxtDatMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
        LimpaLista (0)
    End If
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
    TxtDatMax.BackColor = &H80000016
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatMax_LostFocus()
    TxtDatMax.BackColor = &H80000005
    If Len(TxtDatMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
     '****************************************************************************************************************************
End Sub
