VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmRelLivCiapCaf 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatórios do Cadastro de Bens com Crédito de Icms para Compensação do CIAP"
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
   Icon            =   "FrmRelLivCiapCaf.frx":0000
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
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2760
         Picture         =   "FrmRelLivCiapCaf.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   90
         Picture         =   "FrmRelLivCiapCaf.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   60
         Picture         =   "FrmRelLivCiapCaf.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5160
         Width           =   4500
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
         Height          =   3870
         Left            =   105
         TabIndex        =   4
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   6826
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
            BackColor       =   &H80000018&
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
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   5
            Top             =   330
            Width           =   4035
         End
         Begin VB.Label LblListaRelTool 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            Caption         =   "LblListaRelTool"
            Height          =   195
            Left            =   180
            TabIndex        =   6
            Top             =   3600
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4650
         TabIndex        =   7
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
         Begin VB.ListBox ListaRegistroSelecionado 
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
            Height          =   3000
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   22
            Top             =   2650
            Width           =   3000
         End
         Begin VB.ListBox ListaRegistro 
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
            Height          =   3000
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   21
            Top             =   2650
            Width           =   3000
         End
         Begin VB.ListBox ListaMesAno 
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
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   20
            Top             =   1500
            Width           =   3000
         End
         Begin VB.ListBox ListaMesAnoSelecionado 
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
            Height          =   900
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   19
            Top             =   1500
            Width           =   3000
         End
         Begin VB.PictureBox CmdMesAnoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelLivCiapCaf.frx":0EA8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   18
            ToolTipText     =   "Filtrar"
            Top             =   2040
            Width           =   300
         End
         Begin VB.PictureBox CmdMesAnoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelLivCiapCaf.frx":1072
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   17
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   1740
            Width           =   300
         End
         Begin VB.PictureBox CmdMesAnoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelLivCiapCaf.frx":123C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   16
            ToolTipText     =   "Selecionar Todos"
            Top             =   1440
            Width           =   300
         End
         Begin VB.PictureBox CmdRegistroOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelLivCiapCaf.frx":1406
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   15
            ToolTipText     =   "Filtrar"
            Top             =   4140
            Width           =   300
         End
         Begin VB.PictureBox CmdRegistroNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelLivCiapCaf.frx":15D0
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   14
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   3840
            Width           =   300
         End
         Begin VB.PictureBox CmdRegistroTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelLivCiapCaf.frx":179A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   13
            ToolTipText     =   "Selecionar Todos"
            Top             =   3540
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelLivCiapCaf.frx":1964
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   12
            ToolTipText     =   "Selecionar Todos"
            Top             =   360
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3250
            Picture         =   "FrmRelLivCiapCaf.frx":1B2E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   11
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   660
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmRelLivCiapCaf.frx":1CF8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   10
            ToolTipText     =   "Filtrar"
            Top             =   960
            Width           =   300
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
            Height          =   900
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   9
            Top             =   350
            Width           =   3000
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
            Height          =   900
            Left            =   3700
            Sorted          =   -1  'True
            TabIndex        =   8
            Top             =   350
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
            TabIndex        =   29
            Top             =   5760
            Width           =   6615
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   28
            Top             =   2450
            Width           =   3000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "REGISTROS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   27
            Top             =   2450
            Width           =   3000
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "MÊS/ANO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   26
            Top             =   1300
            Width           =   3000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   25
            Top             =   1300
            Width           =   3000
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESA"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   24
            Top             =   150
            Width           =   3000
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3700
            TabIndex        =   23
            Top             =   150
            Width           =   3000
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   585
         Left            =   120
         TabIndex        =   30
         Top             =   4500
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   1032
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
         Begin VB.TextBox TxtEntIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   32
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtEntFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   31
            Top             =   150
            Width           =   1400
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Entrada :"
            Height          =   195
            Left            =   105
            TabIndex        =   34
            Top             =   150
            Width           =   645
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   33
            Top             =   150
            Width           =   105
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   465
         Left            =   90
         TabIndex        =   35
         Top             =   3960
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
            TabIndex        =   36
            Top             =   180
            Width           =   855
            _Version        =   65536
            _ExtentX        =   1508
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
            Value           =   -1  'True
            Font3D          =   1
         End
         Begin Threed.SSOption OptBaixado 
            Height          =   225
            Left            =   1560
            TabIndex        =   37
            Top             =   180
            Width           =   1125
            _Version        =   65536
            _ExtentX        =   1984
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
            TabIndex        =   38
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
            Font3D          =   1
         End
      End
   End
End
Attribute VB_Name = "FrmRelLivCiapCaf"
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
     CarregaDatas
    Screen.MousePointer = 0
End Sub

Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub Relatorios()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim ALoop                                                                  As Integer
    Dim BLoop                                                                  As Integer
    Dim LoopOk                                                                 As Boolean
    Dim Rel(999)                                                                As String
    Dim RemMax                                                                 As Integer
    Dim Rpt                                                                    As String
    '****************************************************************************************************************************
    Dim RelTxt                                                                 As String
    Dim RelTxtDat                                                              As String
    '****************************************************************************************************************************
    '*************************************************************************************************************************
    RemMax = 0
    '*************************************************************************************************************************
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Cadastro de Bens                        ", 40) + "CafBens_X.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Cadastro de Bens por Ccusto             ", 40) + "CafBensCcusto.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Cadastro de Bens por Grupo              ", 40) + "CafBensGrupo.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Cadastro de Bens por Local              ", 40) + "CafBensLocal.rpt "
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Calc. Depr. Conferencia Resumido        ", 40) + "CafBensCalculoRes.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Calculo Depreciação Conferencia         ", 40) + "CafBensCALCULO.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Declaração de Empenho                   ", 40) + "CafBensEmpenho.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Bens a Baixar              ", 40) + "CafBensBaixar.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Conferencia                ", 40) + "CafBensConf.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Conferencia Sintetica      ", 40) + "CafBensConfSint.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de ConferenciaII              ", 40) + "CafBensConferencia.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Inventario de Bens         ", 40) + "CoCafBensInventario.rpt"
    RemMax = RemMax + 1: Rel(RemMax) = MLeftSt("Relatorio de Valores Atuais por Loja    ", 40) + "CafBensVrAtual.rpt"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + DbaRel + ".Txt"
    '****************************************************************************************************************************
    '************************************* MANTER APENAS O PADRÃO ***************************************************************
    '****************************************************************************************************************************
    If ArquivExiste(Arq) Then Kill Arq
    '****************************************************************************************************************************
    '****************************************************************************************************************************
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
Private Sub ListaRelatorio_Click()
    Me.Caption = Titulo
    LblListaRelTool.Caption = Trim(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41))
End Sub
Private Sub CmdFiltro_Click()
    CarregaEmpresa
    LimparLista ("Empresa")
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
    If UCase(Lista) = UCase("Registro") Then Exit Function
    ListaRegistro.Clear
    ListaRegistroSelecionado.Clear
    If UCase(Lista) = UCase("MesAno") Then Exit Function
    ListaMesAno.Clear
    ListaMesAnoSelecionado.Clear
    If UCase(Lista) = UCase("Empresa") Then Exit Function
End Function
'*********************************************************************************************************************************
'************************************************** Filtrar **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltrar_Click()
    If ListaRelatorio.ListIndex < 0 Then
        '  MsgBox "Selecione um Relatório ...", vbexclamation, "Atenção !!!"
       ' ListaRelatorio.SetFocus
      '  Exit Sub
    End If
   '****************************************************************************************************************************
    CarregaEmpresa
End Sub
'*********************************************************************************************************************************
Private Sub OptAberto_Click(Value As Integer)
    CarregaEmpresa
    LimparLista ("Empresa")
End Sub
'*********************************************************************************************************************************
Private Sub OptBaixado_Click(Value As Integer)
    CarregaEmpresa
    LimparLista ("Empresa")
End Sub
'*********************************************************************************************************************************
Private Sub OptGeral_Click(Value As Integer)
    CarregaEmpresa
    LimparLista ("Empresa")
End Sub
'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Fantasia " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadEmpresa " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    ListaEmpresa.RemoveItem (ListaEmpresa.ListIndex)
    LimparLista ("Empresa")
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    ListaEmpresaSelecionado.RemoveItem (ListaEmpresaSelecionado.ListIndex)
    LimparLista ("Empresa")
    ListaEmpresaSelecionado.SetFocus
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
    LimparLista ("Empresa")
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdEmpresaNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    LimparLista ("Empresa")
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub CmdEmpresaOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Empresa ...", vbExclamation, "Atenção ! ! !"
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
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp " + Chr(13)
        SQL = SQL + " SELECT " + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Empresa ON " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaMesAno
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** MesAno ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaMesAno()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaMesAno.Clear
    ListaMesAnoSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT LivCiapCafItem.MesAno AS MesAno" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCiapCafItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LivCiapCafItem.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LivCiapCafItem.Registro IN (SELECT Registro FROM LivCiapCaf" + Chr(13)
    SQL = SQL + "                             WHERE " + Chr(13)
    SQL = SQL + "                             DataEntrada BETWEEN " + MSqlDat(TxtEntIni) + " AND " + MSqlDat(TxtEntFin) + Chr(13)
    SQL = SQL + "                             AND " + Chr(13)
    SQL = SQL + "                             Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp))"
    SQL = SQL + " GROUP BY LivCiapCafItem.MesAno"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaMesAno.AddItem (Right(TblCons("MesAno"), 2) + "/" + Left(TblCons("MesAno"), 2) + " " + Left(MDataExt(TblCons("MesAno")) + Space(30), 30) + " " + TblCons("MesAno"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaMesAnoDblClick()
    Lista = ListaMesAno
    If Lista = "" Then Exit Sub
    ListaMesAnoSelecionado.AddItem (Lista)
    ListaMesAno.RemoveItem (ListaMesAno.ListIndex)
    LimparLista ("MesAno")
    ListaMesAno.SetFocus
End Sub
Private Sub ListaMesAnoSelecionado_DblClick()
    Lista = ListaMesAnoSelecionado
    If Lista = "" Then Exit Sub
    ListaMesAno.AddItem (Lista)
    ListaMesAnoSelecionado.RemoveItem (ListaMesAnoSelecionado.ListIndex)
    LimparLista ("Registro")
    ListaMesAnoSelecionado.SetFocus
End Sub
Private Sub ListaMesAnoClick()
    LblDisp = ListaMesAno
End Sub
Private Sub ListaMesAnoSelecionado_Click()
    LblDisp = ListaMesAnoSelecionado
End Sub
Private Sub CmdMesAnoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaMesAno.ListCount - 1
        ListaMesAnoSelecionado.AddItem (ListaMesAno.List(A))
    Next A
    LimparLista ("Registro")
    ListaMesAno.Clear
    ListaMesAnoSelecionado.SetFocus
End Sub
Private Sub CmdMesAnoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaMesAnoSelecionado.ListCount - 1
        ListaMesAno.AddItem (ListaMesAnoSelecionado.List(A))
    Next A
    LimparLista ("Registro")
    ListaMesAnoSelecionado.Clear
    ListaMesAno.SetFocus
End Sub
Private Sub CmdMesAnoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaMesAnoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma MesAno ...", vbExclamation, "Atenção ! ! !"
        ListaMesAno.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroMesAnoTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroMesAnoTmp" + Chr(13)
    SQL = SQL + " (MesAno   VARCHAR2(4))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    For A = 0 To ListaMesAnoSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroMesAnoTmp " + Chr(13)
        SQL = SQL + " SELECT " + MSqlStr(Right(ListaMesAnoSelecionado.List(A), 4)) + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE INDEX MesAno ON " + "T" + UsuarioCodigo + "_FiltroMesAnoTmp (MesAno) COMPUTE STATISTICS NOLOGGING"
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
    SQL = " SELECT LivCiapCafItem.Registro AS Registro,CafBens.Descricao AS Descricao" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCiapCafItem,CafBens " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LivCiapCafItem.Registro = CafBens.Registro " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LivCiapCafItem.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LivCiapCafItem.MesAno IN (SELECT MesAno FROM " + "T" + UsuarioCodigo + "_FiltroMesAnoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " LivCiapCafItem.Registro IN (SELECT Registro FROM LivCiapCaf,LivCiapFator" + Chr(13)
    SQL = SQL + "                             WHERE " + Chr(13)
    SQL = SQL + "                             LivCiapCaf.TabelaFator=LivCiapFator.Codigo" + Chr(13)
    SQL = SQL + "                             AND " + Chr(13)
    SQL = SQL + "                             LivCiapCaf.DataEntrada BETWEEN " + MSqlDat(TxtEntIni) + " AND " + MSqlDat(TxtEntFin) + Chr(13)
    SQL = SQL + "                             AND " + Chr(13)
    SQL = SQL + "                             LivCiapCaf.Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp)" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "                          AND (LivCiapCaf.ValorCreditoOk < LivCiapCaf.ValorCredito AND LivCiapCaf.Meses <> LivCiapFator.Meses)   " + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "                          AND (LivCiapCaf.ValorCredito = LivCiapCaf.ValorCreditoOk OR LivCiapCaf.Meses = LivCiapFator.Meses)  " + Chr(13)
    End If
    SQL = SQL + " ) " + Chr(13)
    SQL = SQL + " GROUP BY LivCiapCafItem.Registro,CafBens.Descricao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaRegistro.AddItem (TblCons("Registro") + " " + TblCons("Descricao"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaRegistro_DblClick()
    Lista = ListaRegistro
    If Lista = "" Then Exit Sub
    ListaRegistroSelecionado.AddItem (Lista)
    ListaRegistro.RemoveItem (ListaRegistro.ListIndex)
    LimparLista ("Registro")
    ListaRegistro.SetFocus
End Sub
Private Sub ListaRegistroSelecionado_DblClick()
    Lista = ListaRegistroSelecionado
    If Lista = "" Then Exit Sub
    ListaRegistro.AddItem (Lista)
    ListaRegistroSelecionado.RemoveItem (ListaRegistroSelecionado.ListIndex)
    LimparLista ("Registro")
    ListaRegistroSelecionado.SetFocus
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
    LimparLista ("Registro")
    ListaRegistro.Clear
    ListaRegistroSelecionado.SetFocus
End Sub
Private Sub CmdRegistroNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaRegistroSelecionado.ListCount - 1
        ListaRegistro.AddItem (ListaRegistroSelecionado.List(A))
    Next A
    LimparLista ("Registro")
    ListaRegistroSelecionado.Clear
    ListaRegistro.SetFocus
End Sub
Private Sub CmdRegistroOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRegistroSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Registro ...", vbExclamation, "Atenção ! ! !"
        ListaRegistro.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_FiltroRegistroTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_FiltroRegistroTmp" + Chr(13)
    SQL = SQL + " (Registro   VARCHAR2(10))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    For A = 0 To ListaRegistroSelecionado.ListCount - 1
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_FiltroRegistroTmp " + Chr(13)
        SQL = SQL + " SELECT " + MSqlStr(Left(ListaRegistroSelecionado.List(A), 10)) + " FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_FiltroRegistroTmp (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdImpOK.Enabled = True
    '****************************************************************************************************************************
End Sub
Private Sub CarregaDatas()
    TxtEntIni = ""
    TxtEntFin = ""
    '*******************************************
    Screen.MousePointer = vbHourglass
    '*******************************************
     On Error Resume Next
    '*******************************************
    SQL = "SELECT Min(DataEntrada) AS Resultado FROM LivCiapCaf "
    If OptAberto.Value = True Then
       SQL = SQL + " WHERE (ValorCreditoOk < ValorCredito AND Meses <> 48)   "
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + " WHERE (ValorCredito = ValorCreditoOk OR Meses = 48)  "
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEntIni = TblCons("Resultado")
    Set TblCons = Nothing: DoEvents
     '*******************************************
    SQL = "SELECT Max(DataEntrada) AS Resultado FROM LivCiapCaf "
    If OptAberto.Value = True Then
       SQL = SQL + " WHERE (ValorCreditoOk < ValorCredito AND Meses <> 48)   "
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + " WHERE (ValorCredito = ValorCreditoOk OR Meses = 48)  "
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEntFin = TblCons("Resultado")
    Set TblCons = Nothing: DoEvents
    '*******************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    Dim LjQtd(20) As Double
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Empresa ...", vbExclamation, "Atenção !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    If ListaMesAnoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um MesAno ...", vbExclamation, "Atenção !!!"
        ListaMesAno.SetFocus
        Exit Sub
    End If
    If ListaRegistroSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Registro ...", vbExclamation, "Atenção !!!"
        ListaRegistro.SetFocus
        Exit Sub
    End If
   '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    If OptAberto.Value = False And OptBaixado.Value = False And OptGeral.Value = False Then
        MsgBox "Selecione Aberto/Baixado/Geral ...", vbExclamation, "Atenção   !!!"
        ListaRegistro.SetFocus
        Exit Sub
    End If
    If TxtEntIni = "" Or TxtEntFin = "" Then
       MsgBox "Verifique datas sem preenchimento  ou" + Chr(13) + "selecione pelo menos um Registro ...", vbExclamation, "Atenção   !!!"
       ListaRegistro.SetFocus
       Exit Sub
    End If
    '*******************************************************'
    Screen.MousePointer = vbHourglass
    '*******************************************************'
    Titulo = Me.Caption
    '-------------------------------------------------------
    Me.Caption = "Analisando arquivos..."
    '-------------------------------------------------------
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivCiapCafRel"
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivCiapCafRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCiapCaf " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_FiltroRegistroTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivCiapCafItemRel"
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivCiapCafItemRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCiapCafItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " MesAno IN (SELECT MesAno FROM " + "T" + UsuarioCodigo + "_FiltroMesAnoTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM " + "T" + UsuarioCodigo + "_FiltroRegistroTmp)" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa IN (SELECT Empresa FROM " + "T" + UsuarioCodigo + "_FiltroEmpresaTmp)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '-------------------------------------------------------
    Me.Caption = "Gerando Relatorio..."
    '-------------------------------------------------------
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*******************************************************'
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '*************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
''      '****************************************************************************************************************************
''    Me.Caption = "Gerando Relatorio..."
''    '****************************************************************************************************************************
''    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
''    '****************************************************************************************************************************
''    Imprimir.WindowTitle = Me.Caption
''    '****************************************************************************************************************************
''    Rpt = Replace(Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), "?", TipoEmpresa), UCase(".RPT"), "") + ".RPT"
''    '****************************************************************************************************************************
''    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
''    '****************************************************************************************************************************
''    If UCase(Rpt) = UCase("LivEntrada.rpt") Then Sql_LivEntrada
''    If UCase(Rpt) = UCase("LivEntradaAlf.rpt") Then Sql_LivEntradaAlf
''    If UCase(Rpt) = UCase("LivEntradaCst.rpt") Then Sql_LivEntradaCst
''    If UCase(Rpt) = UCase("LivEntradaCstAlf.rpt") Then Sql_LivEntradaCstAlf
''    If UCase(Rpt) = UCase("LivEntradaCi.rpt") Then Sql_LivEntradaCI
''    If UCase(Rpt) = UCase("LivEntradaCDST.rpt") Then Sql_LivEntradaCDST
''    If UCase(Rpt) = UCase("LivEntradaDifal.rpt") Then Sql_LivEntradaDifal
''    '****************************************************************************************************************************
''    Imprimir.SQLQuery = SQL
''    '****************************************************************************************************************************
''    If UCase(Rpt) = UCase("LivEntrada.rpt") Then
''       '*************************************************************************************************************************
''       RptSub = "LivEntradaSubCfop.rpt"
''       Imprimir.SubreportToChange = RptSub
''       If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntrada_LivEntradaSubCfop
''       Imprimir.SQLQuery = SQL
''       Imprimir.SubreportToChange = ""
''       '*************************************************************************************************************************
''    End If
''    '****************************************************************************************************************************
''    If UCase(Rpt) = UCase("LivEntradaAlf.rpt") Then
''       '*************************************************************************************************************************
''       RptSub = "LivEntradaSubCfop.rpt"
''       Imprimir.SubreportToChange = RptSub
''       If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntrada_LivEntradaSubCfop
''       Imprimir.SQLQuery = SQL
''       Imprimir.SubreportToChange = ""
''       '*************************************************************************************************************************
''    End If
''    '****************************************************************************************************************************
''    If UCase(Rpt) = UCase("LivEntradaCst.rpt") Then
''        '*************************************************************************************************************************
''        RptSub = "LivEntradaSubCfop.rpt"
''        Imprimir.SubreportToChange = RptSub
''        If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntradaCst_LivEntradaSubCfop
''        Imprimir.SQLQuery = SQL
''        Imprimir.SubreportToChange = ""
''        '*************************************************************************************************************************
''    End If
''    '****************************************************************************************************************************
''    If UCase(Rpt) = UCase("LivEntradaCstAlf.rpt") Then
''        '*************************************************************************************************************************
''        RptSub = "LivEntradaSubCfop.rpt"
''        Imprimir.SubreportToChange = RptSub
''        If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntradaCst_LivEntradaSubCfop
''        Imprimir.SQLQuery = SQL
''        Imprimir.SubreportToChange = ""
''        '*************************************************************************************************************************
''    End If
''    '****************************************************************************************************************************
''    If UCase(Rpt) = UCase("LivEntradaCi.rpt") Then
''       '*************************************************************************************************************************
''       RptSub = "LivEntradaResII.rpt"
''       Imprimir.SubreportToChange = RptSub
''       If UCase(RptSub) = UCase("LivEntradaResII.rpt") Then Sql_LivEntradaCi_LivEntradaResII
''       Imprimir.SQLQuery = SQL
''       Imprimir.SubreportToChange = ""
''       '*************************************************************************************************************************
''    End If
''    '****************************************************************************************************************************
''    If UCase(Rpt) = UCase("LivEntradaCDST.rpt") Then
''       '*************************************************************************************************************************
''       RptSub = "LivEntradaResII.rpt"
''       Imprimir.SubreportToChange = RptSub
''       If UCase(RptSub) = UCase("LivEntradaResII.rpt") Then Sql_LivEntradaCDST_LivEntradaResII
''       Imprimir.SQLQuery = SQL
''       Imprimir.SubreportToChange = ""
''       '*************************************************************************************************************************
''    End If
''    '****************************************************************************************************************************
''    If UCase(Rpt) = UCase("LivEntradaDifal.rpt") Then
''       '*************************************************************************************************************************
''       RptSub = "LivEntradaSubCfop.rpt"
''       Imprimir.SubreportToChange = RptSub
''       If UCase(RptSub) = UCase("LivEntradaSubCfop.rpt") Then Sql_LivEntrada_LivEntradaSubCfop
''       Imprimir.SQLQuery = SQL
''       Imprimir.SubreportToChange = ""
''       '*************************************************************************************************************************
''    End If
''    '****************************************************************************************************************************
''    Imprimir.Action = 1
''    '****************************************************************************************************************************
''    '****************************************************************************************************************************
''    '****************************************************************************************************************************
''    '****************************************************************************************************************************
''    Termometro.Visible = False
''    '****************************************************************************************************************************
''    Me.Caption = Titulo
''    '****************************************************************************************************************************
''    Screen.MousePointer = 0

    
    
    
    
    
    
    
    
    
    
    
    
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivEntrada()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEntradaRel.Registro," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada," + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEmissao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Especie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Serie," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Fornecedor," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Cfop," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Uf," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ValorContabil," + Chr(13)
    SQL = SQL + "     LivEntradaRel.BaseCalculoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.AliquotaIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIcms," + Chr(13)
    SQL = SQL + "     LivEntradaRel.ImpostoIpi," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Observacao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.PautaFiscal," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao1," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao2," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsOperacao3," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Numeracao," + Chr(13)
    SQL = SQL + "     LivEntradaRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEntradaRel.Decreto," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CadFornecedor.Razao," + Chr(13)
    SQL = SQL + "     CadFornecedor.IeRg," + Chr(13)
    SQL = SQL + "     CadFornecedor.CnpjCpf," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Periodo," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEntradaRel LivEntradaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadFornecedor CadFornecedor," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Fornecedor = CadFornecedor.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEntradaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEntradaRel.DataEntrada ASC" + Chr(13)
End Sub

'*************************************************************************************
Private Sub TxtEntIni_GotFocus()
    TxtEntIni.SelStart = 0
    TxtEntIni.SelLength = Len(TxtEntIni)
End Sub
Private Sub TxtEntIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEntIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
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
Private Sub TxtEntIni_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEntIni: Mascara: TxtEntIni = MascRet
End Sub
Private Sub TxtEntFin_GotFocus()
    TxtEntFin.SelStart = 0
    TxtEntFin.SelLength = Len(TxtEntFin)
End Sub
Private Sub TxtEntFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEntFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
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
Private Sub TxtEntFin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEntFin: Mascara: TxtEntFin = MascRet
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
