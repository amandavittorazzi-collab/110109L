VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelPisCofinsEntrada 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação de Entradas/Saídas (Memória de Calculo)"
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
   Icon            =   "FrmLivRelPisCofinsEntrada.frx":0000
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
      Begin VB.Frame FraTipo 
         Height          =   555
         Left            =   120
         TabIndex        =   3
         Top             =   3480
         Width           =   4395
         Begin VB.OptionButton OptTipo 
            Caption         =   "Ecfs"
            Height          =   210
            Index           =   2
            Left            =   3060
            TabIndex        =   6
            Top             =   240
            Width           =   1185
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Vendas"
            Height          =   210
            Index           =   1
            Left            =   1560
            TabIndex        =   5
            Top             =   240
            Width           =   1185
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Gems"
            Height          =   210
            Index           =   0
            Left            =   210
            TabIndex        =   4
            Top             =   240
            Value           =   -1  'True
            Width           =   1185
         End
      End
      Begin VB.Frame Frame1 
         Height          =   705
         Left            =   105
         TabIndex        =   7
         Top             =   4080
         Width           =   4395
         Begin VB.TextBox TxtDtIni 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1035
            MaxLength       =   10
            TabIndex        =   9
            Top             =   255
            Width           =   1100
         End
         Begin VB.TextBox TxtDtFin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3135
            MaxLength       =   10
            TabIndex        =   11
            Top             =   255
            Width           =   1100
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
            Height          =   195
            Left            =   135
            TabIndex        =   8
            Top             =   255
            Width           =   450
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "a"
            Height          =   210
            Left            =   2625
            TabIndex        =   10
            Top             =   255
            Width           =   90
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmLivRelPisCofinsEntrada.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmLivRelPisCofinsEntrada.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmLivRelPisCofinsEntrada.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   31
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
         Height          =   3210
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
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
         Left            =   4600
         TabIndex        =   13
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
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6400
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6075
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5750
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   26
            ToolTipText     =   "Classificar"
            Top             =   2920
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   2220
            Index           =   3
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   25
            Top             =   3250
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   21
            ToolTipText     =   "Classificar"
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   6400
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":4364
            Style           =   1  'Graphical
            TabIndex        =   18
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6075
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":4C2E
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5750
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":54F8
            Style           =   1  'Graphical
            TabIndex        =   16
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   780
            Index           =   2
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   20
            Top             =   1870
            Width           =   6690
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   780
            Index           =   1
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   15
            Top             =   480
            Width           =   6690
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
            Left            =   50
            TabIndex        =   24
            Top             =   2910
            Width           =   5600
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":5DC2
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivRelPisCofinsEntrada.frx":668C
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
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
            Left            =   50
            TabIndex        =   19
            Top             =   1510
            Width           =   5600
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
            TabIndex        =   14
            Top             =   140
            Width           =   5600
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
            TabIndex        =   29
            Top             =   5800
            Width           =   6700
         End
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
         Picture         =   "FrmLivRelPisCofinsEntrada.frx":6F56
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "FrmLivRelPisCofinsEntrada"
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
'*********************************************************************************************************************************
Dim CampoData As String
Dim TabelaBase As String
Dim TabelaMov As String
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    TxtDtIni = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    TxtDtFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtIni = "000001"
    TxtFin = "999999"
    OptTipo_Click (0)
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":  LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Cfop":  LstTam(LstMax) = 4
    LstMax = LstMax + 1: LstNom(LstMax) = "TipoMovimento": LstTam(LstMax) = 3
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, MLeftSt("Titulo", 40) + "NomedoRpt"
    Print #1, MLeftSt("PisCofins Ent/Saí-Memória Calculo", 40) + "LivRelPisCofinsEntrada.rpt"
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
    Open Arq For Input As #1
    '****************************************************************************************************************************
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
    ListaRelatorio_Click
End Sub
'*********************************************************************************************************************************
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
Private Sub OptTipo_Click(Index As Integer)
    LimpaLista (0)
    'If Index = 0 Then TabelaBase = "EstGems": CampoData = "Data"
    'If Index = 1 Then TabelaBase = "VendaPedido": CampoData = "DataPedido"
    'If Index = 2 Then TabelaBase = "VendaEcf": CampoData = "Data"
    If Index = 0 Then TabelaBase = "EstGems": TabelaMov = "EstGemsItem":  CampoData = "Data"
    If Index = 1 Then TabelaBase = "VendaPedido": TabelaMov = "VendaPedidoItem":  CampoData = "DataPedido"
    If Index = 2 Then TabelaBase = "VendaEcf": TabelaMov = "VendaEcfCupomItem":  CampoData = "Data"
End Sub
'*********************************************************************************************************************************
Private Sub TxtDtIni_GotFocus()
    If TxtDtIni = "" Or Val(TxtDtIni) = 0 Then
        TxtDtIni = CStr(TblWorkEmp("Data"))
    End If
    TxtDtIni.SelStart = 0
    TxtDtIni.SelLength = Len(TxtDtIni)
    TxtDtIni.BackColor = &H80000016
End Sub
Private Sub TxtDtIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDtIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDtIni_LostFocus()
    TxtDtIni.BackColor = &H80000005
    If Len(TxtDtIni) <> 0 Then
        Set Foco = Me.TxtDtIni
        MascTip = "##/##/####": MascCpo = TxtDtIni: Mascara: TxtDtIni = MascRet
    End If
End Sub
Private Sub TxtDtFin_GotFocus()
    If TxtDtFin = "" Or Val(TxtDtFin) = 0 Then
        TxtDtFin = CStr(TblWorkEmp("Data"))
    End If
    TxtDtFin.SelStart = 0
    TxtDtFin.SelLength = Len(TxtDtFin)
    TxtDtFin.BackColor = &H80000016
End Sub
Private Sub TxtDtFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDtFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDtFin_LostFocus()
    TxtDtFin.BackColor = &H80000005
    If Len(TxtDtFin) <> 0 Then
        Set Foco = Me.TxtDtFin
        MascTip = "##/##/####": MascCpo = TxtDtFin: Mascara: TxtDtFin = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "Livro\Livro.vbp")) Then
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
    If CmdLista(Index * 10 + 2).ToolTipText = "" Then Exit Sub
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
    LimpaLista (Index)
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
        SQL = SQL + " FROM " + TabelaBase + " G,CadEmpresa E" + Chr(13)
        SQL = SQL + " WHERE G." + CampoData + " BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        SQL = SQL + " AND   G.Empresa = E.Codigo" + Chr(13)
        SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " E.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " E.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM " + TabelaBase + " G," + TabelaMov + " L,LivCfop E" + Chr(13)
        SQL = SQL + " WHERE G." + CampoData + " BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        SQL = SQL + " AND   L.Cfop = E.Codigo" + Chr(13)
        SQL = SQL + " AND   G.Registro = L.Registro" + Chr(13)
        SQL = SQL + " AND   G.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins IS NOT NULL)" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "G.Empresa") + Chr(13)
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
    If Index = 3 Then
        'SQL = "SELECT " + Chr(13)
        'SQL = SQL + " E.Codigo AS Codigo," + Chr(13)
        'SQL = SQL + " E.Nome AS Nome" + Chr(13)
        'SQL = SQL + " FROM " + TabelaBase + " G , CadTipoMovimento E" + Chr(13)
        'SQL = SQL + " WHERE G." + CampoData + " BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        'SQL = SQL + " AND   G.TipoMovimento = E.Codigo" + Chr(13)
        'SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins = 'X')" + Chr(13)
        'SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "G.Empresa") + Chr(13)
        'SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "G.Cfop") + Chr(13)
        'SQL = SQL + " GROUP BY" + Chr(13)
        'SQL = SQL + " E.Codigo," + Chr(13)
        'SQL = SQL + " E.Nome"
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " E.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " E.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM " + TabelaBase + " G," + TabelaMov + " L, CadTipoMovimento E" + Chr(13)
        SQL = SQL + " WHERE G." + CampoData + " BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        SQL = SQL + " AND   G.TipoMovimento = E.Codigo" + Chr(13)
        SQL = SQL + " AND   G.Registro = L.Registro" + Chr(13)
        SQL = SQL + " AND   E.IncidentePisCofins = 'X'" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "G.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "L.Cfop") + Chr(13)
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
    SQL = " DROP TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " Filtro1       VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Filtro2       VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Filtro3       VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Filtro4       VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " Filtro5       VARCHAR2(2048) " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For ALoop = 0 To Lista(1).ListCount - 1
        If Lista(1).Selected(ALoop) = True Then
            '********************************************************************************************************************
            SQL = " INSERT INTO " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
            SQL = SQL + " (Empresa,Filtro1,Filtro2,Filtro3,Filtro4,Filtro5)" + Chr(13)
            SQL = SQL + " VALUES ("
            '********************************************************************************************************************
            SQL = SQL + " " + MSqlStr(Right(Lista(1).List(ALoop), 2)) + "," + Chr(13)
            If TabelaBase = "EstGems" Then
                SQL = SQL + " " + MSqlStr("**** E N T R A D A S   -   E S T G E M S ****") + "," + Chr(13)
            End If
            If TabelaBase = "VendaPedido" Then
                SQL = SQL + " " + MSqlStr("**** S A Í D A S   -   V E N D A P E D I D O ****") + "," + Chr(13)
            End If
            If TabelaBase = "VendaEcf" Then
                SQL = SQL + " " + MSqlStr("**** S A Í D A S   -   V E D A E C F ****") + "," + Chr(13)
            End If
            '********************************************************************************************************************
            SQL = SQL + " " + MSqlStr("DATA :" + TxtDtIni + " a " + TxtDtFin) + "," + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " " + MSqlStr(LstNom(1) + ":" + Left(PLstSel("T", Lista(1), LstTam(1), "R", True), 2048)) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr(LstNom(2) + ":" + Left(PLstSel("T", Lista(2), LstTam(2), "R", True), 2048)) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr(LstNom(3) + ":" + Left(PLstSel("T", Lista(3), LstTam(3), "R", True), 2048)) + ")" + Chr(13)
            '********************************************************************************************************************
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    Next ALoop
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivPisCofinsEntradaRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If TabelaBase = "EstGems" Then
        SQL = " CREATE TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivPisCofinsEntradaRel AS" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " G.Empresa," + Chr(13)
        SQL = SQL + " G.Data," + Chr(13)
        SQL = SQL + " G.TipoMovimento," + Chr(13)
        SQL = SQL + " G.Documento," + Chr(13)
        SQL = SQL + " G.DocumentoSerie," + Chr(13)
        SQL = SQL + " I.Cfop," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " P.Nome," + Chr(13)
        SQL = SQL + " I.Quantidade * Embalagem AS Quantidade," + Chr(13)
        SQL = SQL + " I.Total/(I.Quantidade * Embalagem) AS Unitario," + Chr(13)
        SQL = SQL + " I.Total," + Chr(13)
        SQL = SQL + " I.CstPis AS Cst," + Chr(13)
        SQL = SQL + " I.PisBase AS Base," + Chr(13)
        SQL = SQL + " I.AliquotaPis," + Chr(13)
        SQL = SQL + " I.Pis," + Chr(13)
        SQL = SQL + " I.AliquotaCofins," + Chr(13)
        SQL = SQL + " I.Cofins" + Chr(13)
        SQL = SQL + " FROM EstGems G," + Chr(13)
        SQL = SQL + "      EstGemsItem I," + Chr(13)
        SQL = SQL + "      CadProduto P" + Chr(13)
        SQL = SQL + " WHERE G.Registro = I .Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   G.TipoGems = '1'" + Chr(13)
        SQL = SQL + " AND   G." + CampoData + " BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "G.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "I.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "G.TipoMovimento") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If TabelaBase = "VendaPedido" Then
        SQL = " CREATE TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivPisCofinsEntradaRel AS" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " G.Empresa," + Chr(13)
        SQL = SQL + " G.DataPedido AS Data," + Chr(13)
        SQL = SQL + " G.TipoMovimento," + Chr(13)
        SQL = SQL + " G.Nota AS Documento," + Chr(13)
        SQL = SQL + " G.Serie AS DocumentoSerie," + Chr(13)
        SQL = SQL + " I.Cfop," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " P.Nome," + Chr(13)
        SQL = SQL + " I.Quantidade AS Quantidade," + Chr(13)
        SQL = SQL + " DECODE(I.Quantidade,0,0, ROUND(I.Total/I.Quantidade,2)) AS Unitario," + Chr(13)
        SQL = SQL + " I.Total," + Chr(13)
        SQL = SQL + " I.CstPis AS Cst," + Chr(13)
        SQL = SQL + " I.PisBase AS Base," + Chr(13)
        SQL = SQL + " I.AliquotaPis," + Chr(13)
        SQL = SQL + " I.Pis," + Chr(13)
        SQL = SQL + " I.AliquotaCofins," + Chr(13)
        SQL = SQL + " I.Cofins" + Chr(13)
        SQL = SQL + " FROM VendaPedido G," + Chr(13)
        SQL = SQL + "      VendaPedidoItem I," + Chr(13)
        SQL = SQL + "      CadProduto P" + Chr(13)
        SQL = SQL + " WHERE G.Registro = I .Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   G.EntSai = 'S'" + Chr(13)
        SQL = SQL + " AND   G." + CampoData + " BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        SQL = SQL + " AND   G.TipoMovimento IN(SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins= 'X')" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "G.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "I.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "G.TipoMovimento") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If TabelaBase = "VendaEcf" Then
        SQL = " CREATE TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivPisCofinsEntradaRel AS" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " G.Empresa," + Chr(13)
        SQL = SQL + " G.Data," + Chr(13)
        SQL = SQL + " G.TipoMovimento," + Chr(13)
        SQL = SQL + " I.Cupom AS Documento," + Chr(13)
        SQL = SQL + " G.Ecf AS DocumentoSerie," + Chr(13)
        SQL = SQL + " I.Cfop," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " P.Nome," + Chr(13)
        SQL = SQL + " I.Quantidade AS Quantidade," + Chr(13)
        SQL = SQL + " DECODE(I.Quantidade,0,0, ROUND(I.Total/I.Quantidade,2)) AS Unitario," + Chr(13)
        SQL = SQL + " I.Total," + Chr(13)
        SQL = SQL + " I.CstPis AS Cst," + Chr(13)
        SQL = SQL + " I.PisBase AS Base," + Chr(13)
        SQL = SQL + " I.AliquotaPis," + Chr(13)
        SQL = SQL + " I.Pis," + Chr(13)
        SQL = SQL + " I.AliquotaCofins," + Chr(13)
        SQL = SQL + " I.Cofins" + Chr(13)
        SQL = SQL + " FROM VendaEcf G," + Chr(13)
        SQL = SQL + "      VendaEcfCupomItem I," + Chr(13)
        SQL = SQL + "      CadProduto P" + Chr(13)
        SQL = SQL + " WHERE G.Registro = I .Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   G." + CampoData + " BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "G.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "I.Cfop") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "G.TipoMovimento") + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Me.Caption = "Gerando Indices..."
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Empresa ON " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivPisCofinsEntradaRel (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivPisCofinsEntradaRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Cfop ON " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivPisCofinsEntradaRel (Cfop) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX TipoMovimento ON " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivPisCofinsEntradaRel (TipoMovimento) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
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
    If UCase(Rpt) = UCase("LivRelPisCofinsEntrada.rpt") Then
        '************************************************************************************************************************
        Sql_LivRelPisCofinsEntrada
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
Private Sub Sql_LivRelPisCofinsEntrada()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Empresa," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Data," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Documento," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.DocumentoSerie," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Produto," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Nome," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Quantidade," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Unitario," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Total," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Cst," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Base," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.AliquotaPis," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Pis," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.AliquotaCofins," + Chr(13)
    SQL = SQL + "     LivPisCofinsEntradaRel.Cofins," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadProduto.Dip," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro1," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro2," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro3," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro4," + Chr(13)
    SQL = SQL + "     WorkEmpObs.Filtro5," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivPisCofinsEntradaRel LivPisCofinsEntradaRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadProduto CadProduto," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivPisCofinsEntradaRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivPisCofinsEntradaRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivPisCofinsEntradaRel.Produto = CadProduto.Codigo" + Chr(13)
    SQL = SQL + " AND   LivPisCofinsEntradaRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY LivPisCofinsEntradaRel.Data ASC," + Chr(13)
    SQL = SQL + "          LivPisCofinsEntradaRel.Documento ASC"
End Sub
'********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

