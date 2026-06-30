VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmRelSicProjDemanda 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatorio Estatística de Vendas-Projeção de Demanda"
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
   Icon            =   "FrmRelSicProjDemanda.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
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
      Begin VB.CommandButton CmdGridEstEmpresa 
         Caption         =   "Consultar Análises e Demandas Inteligente"
         Height          =   810
         Left            =   100
         Picture         =   "FrmRelSicProjDemanda.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Iniciar Filtro"
         Top             =   3510
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmRelSicProjDemanda.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   5880
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmRelSicProjDemanda.frx":0EDE
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmRelSicProjDemanda.frx":11E8
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.Frame FraData 
         Height          =   540
         Left            =   100
         TabIndex        =   8
         Top             =   4290
         Width           =   4400
         Begin VB.TextBox TxtFinal 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   12
            Top             =   150
            Width           =   1100
         End
         Begin VB.TextBox TxtInicial 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   10
            Top             =   150
            Width           =   1100
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   11
            Top             =   180
            Width           =   120
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Produtos :"
            Height          =   210
            Left            =   100
            TabIndex        =   9
            Top             =   180
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         Height          =   555
         Left            =   100
         TabIndex        =   4
         Top             =   2880
         Width           =   4400
         Begin VB.TextBox TxtDias 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2910
            TabIndex        =   6
            Text            =   "30"
            Top             =   150
            Width           =   585
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Quantidade de Dias de Vendas :"
            Height          =   210
            Left            =   360
            TabIndex        =   5
            Top             =   210
            Width           =   2340
         End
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
         Left            =   100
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
         TabIndex        =   16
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
            Index           =   3
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   36
            Top             =   1870
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5750
            Picture         =   "FrmRelSicProjDemanda.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   35
            ToolTipText     =   "Classificar"
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6075
            Picture         =   "FrmRelSicProjDemanda.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6400
            Picture         =   "FrmRelSicProjDemanda.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   1520
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   4
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   32
            Top             =   3250
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   5750
            Picture         =   "FrmRelSicProjDemanda.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   31
            ToolTipText     =   "Classificar"
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   6075
            Picture         =   "FrmRelSicProjDemanda.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   6400
            Picture         =   "FrmRelSicProjDemanda.frx":4364
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   6405
            Picture         =   "FrmRelSicProjDemanda.frx":4C2E
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   4335
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   6090
            Picture         =   "FrmRelSicProjDemanda.frx":54F8
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   4335
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   51
            Left            =   5760
            Picture         =   "FrmRelSicProjDemanda.frx":5DC2
            Style           =   1  'Graphical
            TabIndex        =   26
            ToolTipText     =   "Classificar"
            Top             =   4335
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   5
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   25
            Top             =   4665
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmRelSicProjDemanda.frx":668C
            Style           =   1  'Graphical
            TabIndex        =   24
            ToolTipText     =   "Filtrar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmRelSicProjDemanda.frx":6F56
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmRelSicProjDemanda.frx":7820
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
            TabIndex        =   21
            Top             =   465
            Width           =   3750
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   1970
            Picture         =   "FrmRelSicProjDemanda.frx":80EA
            Style           =   1  'Graphical
            TabIndex        =   20
            ToolTipText     =   "Classificar"
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   2300
            Picture         =   "FrmRelSicProjDemanda.frx":89B4
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   135
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   2630
            Picture         =   "FrmRelSicProjDemanda.frx":927E
            Style           =   1  'Graphical
            TabIndex        =   18
            ToolTipText     =   "Filtrar"
            Top             =   135
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   1
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   17
            Top             =   465
            Width           =   2900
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
            TabIndex        =   42
            Top             =   5800
            Width           =   6700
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
            TabIndex        =   41
            Top             =   1510
            Width           =   5700
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmRelSicProjDemanda.frx":9B48
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmRelSicProjDemanda.frx":A412
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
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
            TabIndex        =   40
            Top             =   2910
            Width           =   5700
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
            TabIndex        =   39
            Top             =   4320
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
            Left            =   3000
            TabIndex        =   38
            Top             =   120
            Width           =   2750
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
            TabIndex        =   37
            Top             =   120
            Width           =   1900
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   225
         Left            =   100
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
         Picture         =   "FrmRelSicProjDemanda.frx":ACDC
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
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
         Left            =   100
         TabIndex        =   3
         Top             =   2550
         Width           =   4395
      End
   End
End
Attribute VB_Name = "FrmRelSicProjDemanda"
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
    TxtDias = "30"
    LblBase.Caption = "DATA BASE : " + Format(CDate(TblWorkEmp("Data") - MVal(TxtDias)), "DD/MM/YYYY")
    DataBase = Format(CDate(TblWorkEmp("Data") - MVal(TxtDias)), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtInicial = PSqlMinTab("CadProduto", "Codigo")
    TxtFinal = PSqlMaxTab("CadProduto", "Codigo")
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
Private Sub CmdGridEstEmpresa_Click()
    FrmGridEstEmpresa.Show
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
Private Sub TxtDias_GotFocus()
    TxtDias.SelStart = 0
    TxtDias.SelLength = Len(TxtDias)
    TxtDias.BackColor = &H80000016
End Sub
Private Sub TxtDias_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDias_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}":  LimpaLista (0): Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDias_LostFocus()
    TxtDias.BackColor = &H80000005
    LblBase.Caption = "DATA BASE : " + Format(CDate(TblWorkEmp("Data") - MVal(TxtDias)), "DD/MM/YYYY")
    DataBase = Format(CDate(TblWorkEmp("Data") - MVal(TxtDias)), "DD/MM/YYYY")
End Sub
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
        SQL = SQL + " FROM CadEmpresa E,EstMovimento M" + Chr(13)
        SQL = SQL + " WHERE E.Codigo = M.Empresa" + Chr(13)
        SQL = SQL + " AND   M.Produto BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   M.Data >= " + MSqlDat(DataBase) + Chr(13)
        SQL = SQL + " AND   M.Tipo = " + MSqlStr("SAIDA.FAT") + Chr(13)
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
        SQL = SQL + " FROM CadProduto P,CadProdutoGrupo G,EstMovimento M" + Chr(13)
        SQL = SQL + " WHERE P.Grupo = G.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Codigo = M.Produto" + Chr(13)
        SQL = SQL + " AND   M.Produto BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   M.Data >= " + MSqlDat(DataBase) + Chr(13)
        SQL = SQL + " AND   M.Tipo = " + MSqlStr("SAIDA.FAT") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "M.Empresa") + Chr(13)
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
        SQL = SQL + " FROM CadProduto P,CadProdutoClasse C,EstMovimento M" + Chr(13)
        SQL = SQL + " WHERE P.Codigo = M.Produto" + Chr(13)
        SQL = SQL + " AND   P.Classe = C.Codigo" + Chr(13)
        SQL = SQL + " AND   M.Produto BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   M.Data >= " + MSqlDat(DataBase) + Chr(13)
        SQL = SQL + " AND   M.Tipo = " + MSqlStr("SAIDA.FAT") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "M.Empresa") + Chr(13)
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
        SQL = SQL + " FROM CadProduto P,CadProdutoEspecificacao E,EstMovimento M" + Chr(13)
        SQL = SQL + " WHERE P.Codigo = M.Produto" + Chr(13)
        SQL = SQL + " AND   P.Especificacao= E.Codigo" + Chr(13)
        SQL = SQL + " AND   M.Produto BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   M.Data >= " + MSqlDat(DataBase) + Chr(13)
        SQL = SQL + " AND   M.Tipo = " + MSqlStr("SAIDA.FAT") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "M.Empresa") + Chr(13)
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
        SQL = SQL + " FROM CadProduto P,CadProdutoSetor S,EstMovimento M" + Chr(13)
        SQL = SQL + " WHERE P.Codigo = M.Produto" + Chr(13)
        SQL = SQL + " AND   P.Setor= S.Codigo" + Chr(13)
        SQL = SQL + " AND   M.Produto BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
        SQL = SQL + " AND   M.Data >= " + MSqlDat(DataBase) + Chr(13)
        SQL = SQL + " AND   M.Tipo = " + MSqlStr("SAIDA.FAT") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "M.Empresa") + Chr(13)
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
    Termometro.Max = 25
    Termometro.Visible = True
    '****************************************************************************************************************************
    Me.Caption = "SELECIONANDO ARQUIVOS ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".SicProjDemandaRel"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 1
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".SicProjDemandaRel AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " M.Empresa AS Empresa,M.Produto AS Produto,SUM(Quantidade) AS Venda," + MSqlNum(TxtDias) + " AS Dias,0 AS Estoque,0 AS Disponivel" + Chr(13)
    SQL = SQL + " FROM CadProduto P,EstMovimento M" + Chr(13)
    SQL = SQL + " WHERE P.Codigo = M.Produto" + Chr(13)
    SQL = SQL + " AND   M.Produto BETWEEN " + MSqlStr(TxtInicial) + " AND " + MSqlStr(TxtFinal) + Chr(13)
    SQL = SQL + " AND   M.Data >= " + MSqlDat(DataBase) + Chr(13)
    SQL = SQL + " AND   M.Tipo = " + MSqlStr("SAIDA.FAT") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "L", True, "M.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "L", True, "P.Grupo") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "L", True, "P.Classe") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(4), LstTam(4), "L", True, "P.Especificacao") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "L", True, "P.Setor") + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " M.Empresa,M.Produto"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 8
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Codigo ON " + UsuarioOracle + ".SicProjDemandaRel (Codigo,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 9
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Empresa ON " + UsuarioOracle + ".SicProjDemandaRel (Empresa,Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 10
    '****************************************************************************************************************************
    Me.Caption = "ANALISANDO ESTOQUE..."
    '****************************************************************************************************************************
    For Allop = 0 To Lista(1).ListCount - 1
        If Lista(1).Selected(ALoop) = True Then
            SQL = " UPDATE " + UsuarioOracle + ".SicProjDemandaRel A SET" + Chr(13)
            SQL = SQL + " (A.Estoque" + Chr(13)
            SQL = SQL + " )                = (SELECT " + Chr(13)
            SQL = SQL + "                     B.Empresa" + Left(Lista(1).List(ALoop), 2) + Chr(13)
            SQL = SQL + "                     FROM CadProdutoEstoque B" + Chr(13)
            SQL = SQL + "                     WHERE A.Produto = B.Codigo" + Chr(13)
            SQL = SQL + "                     AND   A.Empresa = " + MSqlStr(Left(Lista(1).List(ALoop), 2)) + Chr(13)
            SQL = SQL + "                   )" + Chr(13)
            SQL = SQL + " WHERE EXISTS (SELECT 1 FROM CadProdutoEstoque B " + Chr(13)
            SQL = SQL + "               WHERE A.Produto = B.Codigo" + Chr(13)
            SQL = SQL + "                     AND   A.Empresa = " + MSqlStr(Left(Lista(1).List(ALoop), 2)) + Chr(13)
            SQL = SQL + "               )"
            AbreTabela.SqlSELECT (SQL)
        End If
    Next Allop
    Termometro.Value = 15
    '****************************************************************************************************************************
    Me.Caption = "ANALISANDO DESPONIVEL"
    '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".SicProjDemandaRel A SET" + Chr(13)
    SQL = SQL + " Disponivel = Estoque / Venda / Dias " + Chr(13)
    SQL = SQL + " WHERE Venda <> 0"
    SQL = SQL + " AND   Estoque > 0"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 20
    '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".SicProjDemandaRel A SET" + Chr(13)
    SQL = SQL + " Disponivel = 99999 " + Chr(13)
    SQL = SQL + " WHERE Venda =  0" + Chr(13)
    SQL = SQL + " AND   Estoque > 0"
    AbreTabela.SqlSELECT (SQL)
    Termometro.Value = 25
    '****************************************************************************************************************************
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

