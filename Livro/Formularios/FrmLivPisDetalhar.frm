VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivPisDetalhar 
   Caption         =   "Resumo de Apuração de PIS e COFINS (Detalhado)"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivPisDetalhar.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.ListBox ListaRelSort 
      BackColor       =   &H00FEF2FF&
      BeginProperty Font 
         Name            =   "Lucida Console"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   4830
      Sorted          =   -1  'True
      TabIndex        =   37
      Top             =   3090
      Width           =   1695
   End
   Begin VB.Frame FraOk 
      Height          =   6435
      Left            =   30
      TabIndex        =   0
      Top             =   -30
      Width           =   11415
      Begin VBUProgressBarControl.VBUProgress XTermometro 
         Height          =   165
         Left            =   180
         Top             =   2640
         Width           =   4245
         _ExtentX        =   7488
         _ExtentY        =   291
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
         FillColor       =   65280
         Picture         =   "FrmLivPisDetalhar.frx":08CA
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&Visualisar"
         Height          =   1300
         Left            =   90
         Picture         =   "FrmLivPisDetalhar.frx":08E6
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   5000
         Width           =   2200
      End
      Begin VB.CommandButton CmdDetalhar 
         Caption         =   "&Não Detalhar"
         Height          =   1300
         Left            =   2310
         Picture         =   "FrmLivPisDetalhar.frx":0BF0
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   5000
         Width           =   1100
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         Height          =   1300
         Left            =   3420
         Picture         =   "FrmLivPisDetalhar.frx":0EFA
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   5000
         Width           =   1100
      End
      Begin VB.Frame Frame3 
         Height          =   465
         Left            =   120
         TabIndex        =   12
         Top             =   4470
         Width           =   4400
         Begin VB.OptionButton OptAnal 
            Caption         =   "Produto"
            Height          =   210
            Index           =   2
            Left            =   3270
            TabIndex        =   36
            ToolTipText     =   "Posivel a seleção de apenas um único dia ..."
            Top             =   180
            Width           =   945
         End
         Begin VB.OptionButton OptAnal 
            Caption         =   "Documento"
            Height          =   210
            Index           =   0
            Left            =   90
            TabIndex        =   13
            Top             =   180
            Value           =   -1  'True
            Width           =   1125
         End
         Begin VB.OptionButton OptAnal 
            Caption         =   "Detalhes"
            Height          =   210
            Index           =   1
            Left            =   1740
            TabIndex        =   14
            ToolTipText     =   "Posivel a seleção de apenas um único dia ..."
            Top             =   180
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         Height          =   645
         Left            =   120
         TabIndex        =   1
         Top             =   2790
         Width           =   4400
         Begin VB.OptionButton OptTipo 
            Caption         =   "Ecf"
            Height          =   225
            Index           =   4
            Left            =   3510
            TabIndex        =   6
            Top             =   240
            Width           =   615
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Dev.a Fornecedores"
            Height          =   225
            Index           =   3
            Left            =   1650
            TabIndex        =   5
            Top             =   360
            Width           =   1785
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Faturamento"
            Height          =   225
            Index           =   2
            Left            =   1650
            TabIndex        =   4
            Top             =   150
            Width           =   1725
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Dev.Clientes"
            Height          =   225
            Index           =   1
            Left            =   120
            TabIndex        =   3
            Top             =   360
            Width           =   1515
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Compras/Desp"
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   2
            Top             =   150
            Value           =   -1  'True
            Width           =   1515
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   600
         Left            =   120
         TabIndex        =   7
         Top             =   3400
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   1058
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
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   11
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   9
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2700
            TabIndex        =   10
            Top             =   200
            Width           =   105
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Período  :"
            Height          =   195
            Left            =   240
            TabIndex        =   8
            Top             =   210
            Width           =   705
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4560
         TabIndex        =   18
         Top             =   150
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
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2085
            Index           =   3
            Left            =   4530
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   30
            Top             =   510
            Width           =   2220
         End
         Begin VB.ListBox ListaRel 
            BackColor       =   &H00FEF2FF&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3030
            Left            =   30
            TabIndex        =   34
            Top             =   2730
            Width           =   6705
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   3555
            Picture         =   "FrmLivPisDetalhar.frx":1204
            Style           =   1  'Graphical
            TabIndex        =   26
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   3885
            Picture         =   "FrmLivPisDetalhar.frx":1ACE
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   4215
            Picture         =   "FrmLivPisDetalhar.frx":2398
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   150
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2085
            Index           =   1
            Left            =   90
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   20
            Top             =   510
            Width           =   2100
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   1895
            Picture         =   "FrmLivPisDetalhar.frx":2C62
            Style           =   1  'Graphical
            TabIndex        =   23
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   1565
            Picture         =   "FrmLivPisDetalhar.frx":352C
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   1235
            Picture         =   "FrmLivPisDetalhar.frx":3DF6
            Style           =   1  'Graphical
            TabIndex        =   21
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2085
            Index           =   2
            Left            =   2240
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   25
            Top             =   510
            Width           =   2300
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6435
            Picture         =   "FrmLivPisDetalhar.frx":46C0
            Style           =   1  'Graphical
            TabIndex        =   33
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6105
            Picture         =   "FrmLivPisDetalhar.frx":4C4A
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5775
            Picture         =   "FrmLivPisDetalhar.frx":5514
            Style           =   1  'Graphical
            TabIndex        =   31
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.Image Image2 
            Height          =   3060
            Left            =   90
            Picture         =   "FrmLivPisDetalhar.frx":5DDE
            Stretch         =   -1  'True
            Top             =   2700
            Width           =   6630
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(1)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   1
            Left            =   90
            TabIndex        =   19
            Top             =   165
            Width           =   1100
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(2)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   2
            Left            =   2240
            TabIndex        =   24
            Top             =   165
            Width           =   1300
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(3)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   3
            Left            =   4560
            TabIndex        =   29
            Top             =   165
            Width           =   1200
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
            TabIndex        =   35
            Top             =   5800
            Width           =   6700
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivPisDetalhar.frx":9B36
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmLivPisDetalhar.frx":A400
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2595
         Left            =   90
         Picture         =   "FrmLivPisDetalhar.frx":ACCA
         Stretch         =   -1  'True
         Top             =   240
         Width           =   4425
      End
   End
End
Attribute VB_Name = "FrmLivPisDetalhar"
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
    '****************************************************************************************************************************
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara
    TxtDatMin = MascRet
    '****************************************************************************************************************************
    For A = 1 To 31
        If Format(CDate(MascRet) + A, "MMYY") <> Format(CDate(MascRet), "MMYY") Then Exit For
        Final = Format(CDate(MascRet) + A, "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = Final: Mascara
    TxtDatMax = MascRet
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaRel.Clear
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":   LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Registro":  LstTam(LstMax) = 10
    LstMax = LstMax + 1: LstNom(LstMax) = "Documento": LstTam(LstMax) = 16
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    IniciaFiltro
    XTermometro.Value = 0
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
    ListaRel.Clear
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDatMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
    IniciaFiltro
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
    ListaRel.Clear
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDatMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
    IniciaFiltro
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub OptAnal_Click(Index As Integer)
    IniciaFiltro
End Sub
Private Sub OptTipo_Click(Index As Integer)
    IniciaFiltro
End Sub
Private Sub IniciaFiltro()
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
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
    ListaRel.Clear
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
Private Sub Lista_ItemCheck(Index As Integer, Item As Integer)
    If CmdLista(Index * 10 + 2).ToolTipText = "" Then Exit Sub
    '************************************************************************************************************************
    If (OptAnal(1).Value = True Or OptAnal(2).Value = True) And Index < 3 Then
        For A = 0 To Lista(Index).ListCount - 1
            If A <> Lista(Index).ListIndex Then
               Lista(Index).Selected(A) = False
            End If
        Next A
    End If
    '************************************************************************************************************************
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
    '************************************************************************************************************************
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
        CarregaMovimento
        Exit Function
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '****************************************************************************************************************************
    ListaRel.Visible = True
    ListaRelSort.Visible = False
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 1 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Fantasia AS Nome" + Chr(13)
        SQL = SQL + " FROM LivPisCofins B,CadEmpresa V" + Chr(13)
        SQL = SQL + " WHERE B.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + " AND   B.Empresa = V.Codigo " + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Fantasia"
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
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    If Index = 2 Then
        '************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " B.Registro AS Codigo," + Chr(13)
        SQL = SQL + " B.Data AS Data" + Chr(13)
        SQL = SQL + " FROM LivPisCofins B" + Chr(13)
        SQL = SQL + " WHERE B.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivPisCofinsGems)" + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivPisCofinsPedidoDvCli)" + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivPisCofinsPedido)" + Chr(13)
        If OptTipo(3).Value = True Then SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivPisCofinsPedidoDv)" + Chr(13)
        If OptTipo(4).Value = True Then SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivPisCofinsEcf)" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " B.Registro," + Chr(13)
        SQL = SQL + " B.Data"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + Format(TblCons("Data"), "YYYYMMDD") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(Format(TblCons("Data"), "YYYYMMDD")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 3 Then
        SQL = " SELECT " + Chr(13)
        If OptTipo(0) = True Then
            SQL = SQL + " V.Gems AS Documento," + Chr(13)
            SQL = SQL + " S.DocumentoEspecie||S.Documento AS Numero" + Chr(13)
            SQL = SQL + " FROM LivPisCofins B,LivPisCofinsGems V,EstGems S" + Chr(13)
            SQL = SQL + " WHERE B.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(2), 16, "R", True, "B.Registro") + Chr(13)
            SQL = SQL + " AND   B.Registro = V.Registro" + Chr(13)
            SQL = SQL + " AND   V.Gems = S.Registro" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " V.Gems," + Chr(13)
            SQL = SQL + " S.DocumentoEspecie||S.Documento"
        End If
        If OptTipo(1) = True Or OptTipo(2) = True Or OptTipo(3) = True Then
            SQL = SQL + " V.Pedido AS Documento," + Chr(13)
            If OptTipo(2) = True Or OptTipo(3) = True Then
                SQL = SQL + " S.Nota AS Numero" + Chr(13)
            Else
                SQL = SQL + " S.Documento AS Numero" + Chr(13)
            End If
            SQL = SQL + " FROM LivPisCofins B,"
            If OptTipo(1) = True Then SQL = SQL + "LivPisCofinsPedidoDvCli V,Estgems S" + Chr(13)
            If OptTipo(2) = True Then SQL = SQL + "LivPisCofinsPedido V,VendaPedido S" + Chr(13)
            If OptTipo(3) = True Then SQL = SQL + "LivPisCofinsPedidoDv V,VendaPedido S" + Chr(13)
            SQL = SQL + " WHERE B.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "B.Registro") + Chr(13)
            SQL = SQL + " AND   B.Registro = V.Registro" + Chr(13)
            SQL = SQL + " AND   V.Pedido = S.Registro" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " V.Pedido," + Chr(13)
            If OptTipo(2) = True Or OptTipo(3) = True Then
                SQL = SQL + " S.Nota"
            Else
                SQL = SQL + " S.Documento"
            End If
        End If
        If OptTipo(4) = True Then
            SQL = SQL + " V.Ecf AS Documento," + Chr(13)
            SQL = SQL + " S.Ecf AS Numero" + Chr(13)
            SQL = SQL + " FROM LivPisCofins B,LivPisCofinsEcf V,VendaEcf S" + Chr(13)
            SQL = SQL + " WHERE B.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
            SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "B.Registro") + Chr(13)
            SQL = SQL + " AND   B.Registro = V.Registro" + Chr(13)
            SQL = SQL + " AND   V.Ecf = S.Registro" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " V.Ecf," + Chr(13)
            SQL = SQL + " S.Ecf"
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Documento") + "-" + TblCons("Numero") + Space(220), 220) + TblCons("Documento"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Numero")) + "-" + TblCons("Documento") + Space(220), 220) + TblCons("Documento"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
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

Private Sub CarregaMovimento()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaRel.Visible = False
    ListaRelSort.Visible = False
    ListaRel.Clear
    ListaRelSort.Clear
    '****************************************************************************************************************************
    TotalBaseApur = 0
    TotalPisApur = 0
    TotalCofinsApur = 0
    TotalTotalApur = 0
    TotalValorContabilApur = 0
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Ms = "Para imprimir use Fonte Tamanho 6 - Paisagem": ListaRel.AddItem (Ms)
    Ms = String(246, "*"): ListaRel.AddItem (Ms)
    If OptAnal(2).Value = False Then
       Ms = "RESUMO DE PIS/COFINS       " + TxtDatMin + " A " + TxtDatMax
    Else
       Ms = "     RESUMO DE PIS/COFINS  " + TxtDatMin + " A " + TxtDatMax
    End If
    If OptTipo(0).Value = True Then Ms = Ms + "                           COMPRAS": TabItem = "EstgemsItem"
    If OptTipo(1).Value = True Then Ms = Ms + "                       DEV.CLIENTE": TabItem = "EstgemsItem"
    If OptTipo(2).Value = True Then Ms = Ms + "                       FATURAMENTO": TabItem = "VendaPedidoItem"
    If OptTipo(3).Value = True Then Ms = Ms + "                  DEV.FORNECEDORES": TabItem = "VendaPedidoItem"
    If OptTipo(4).Value = True Then Ms = Ms + "                       VENDAS ECFS": TabItem = "VendaEcfCupomItem"
    Ms = Ms + Space(143) + Format(Date, "DD/MM/YYYY") + " " + CStr(Time)
    If OptAnal(2).Value = False Then ListaRel.AddItem (Ms) Else ListaRelSort.AddItem (Ms)
    Ms = String(246, "*"): ListaRel.AddItem (Ms)
    For A = 0 To Lista(1).ListCount - 1
        If Lista(1).Selected(A) = True Then
            Ms = Trim(Left(Lista(1).List(A), 30)): ListaRel.AddItem (Ms)
        End If
    Next A
    Ms = String(246, "*"): ListaRel.AddItem (Ms)
    '****************************************************************************************************************************
    If OptAnal(0).Value = True Then
        '********************************************************************************************************************
        Ms = " REGISTRO     DATA    DOCUMENTO  REG.LCTO CFOP              BASE            PIS         COFINS          TOTAL   VALOR CONTABIL"
        ListaRel.AddItem (Ms)
        Ms = String(246, "-"): ListaRel.AddItem (Ms)
        '********************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    If OptTipo(0) = True Then
        DC = "C"
        SQL = SQL + " V.Registro AS Registro," + Chr(13)
        SQL = SQL + " B.Data AS Data," + Chr(13)
        SQL = SQL + " S.DocumentoEspecie||S.Documento AS Documento," + Chr(13)
        SQL = SQL + " S.Registro AS RegLcto," + Chr(13)
        SQL = SQL + " S.Cfop AS Cfop," + Chr(13)
        SQL = SQL + " V.PisBase AS Base," + Chr(13)
        SQL = SQL + " V.PisImposto AS PisImposto," + Chr(13)
        SQL = SQL + " V.CofinsImposto AS CofinsImposto," + Chr(13)
        SQL = SQL + " V.PisImposto + V.CofinsImposto AS Total," + Chr(13)
        SQL = SQL + " V.ValorContabil AS ValorContabil" + Chr(13)
        SQL = SQL + " FROM LivPisCofins B,LivPisCofinsGems V,EstGems S" + Chr(13)
        SQL = SQL + " WHERE B.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "B.Registro") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "S.Registro") + Chr(13)
        SQL = SQL + " AND   B.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   V.Gems = S.Registro" + Chr(13)
        SQL = SQL + " ORDER BY" + Chr(13)
        SQL = SQL + " V.Gems," + Chr(13)
        SQL = SQL + " S.DocumentoEspecie||S.Documento"
    End If
    If OptTipo(1) = True Or OptTipo(2) = True Or OptTipo(3) = True Then
        SQL = SQL + " V.Registro AS Registro," + Chr(13)
        SQL = SQL + " B.Data AS Data," + Chr(13)
        If OptTipo(2) = True Or OptTipo(3) = True Then
            SQL = SQL + " S.Nota AS Documento," + Chr(13)
        Else
            SQL = SQL + " S.Documento AS Documento," + Chr(13)
        End If
        SQL = SQL + " S.Registro AS RegLcto," + Chr(13)
        SQL = SQL + " S.Cfop AS Cfop," + Chr(13)
        SQL = SQL + " V.PisBase AS Base," + Chr(13)
        SQL = SQL + " V.PisImposto AS PisImposto," + Chr(13)
        SQL = SQL + " V.CofinsImposto AS CofinsImposto," + Chr(13)
        SQL = SQL + " V.PisImposto + V.CofinsImposto AS Total," + Chr(13)
        SQL = SQL + " V.ValorContabil AS ValorContabil" + Chr(13)
        SQL = SQL + " FROM LivPisCofins B,"
        If OptTipo(1) = True Then SQL = SQL + "LivPisCofinsPedidoDvCli V,Estgems S" + Chr(13): DC = "C"
        If OptTipo(2) = True Then SQL = SQL + "LivPisCofinsPedido V,VendaPedido S" + Chr(13): DC = "D"
        If OptTipo(3) = True Then SQL = SQL + "LivPisCofinsPedidoDv V,VendaPedido S" + Chr(13): DC = "C"
        SQL = SQL + " WHERE B.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "B.Registro") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "S.Registro") + Chr(13)
        SQL = SQL + " AND   B.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   V.Pedido = S.Registro" + Chr(13)
        SQL = SQL + " ORDER BY" + Chr(13)
        SQL = SQL + " V.Pedido," + Chr(13)
         If OptTipo(2) = True Or OptTipo(3) = True Then
            SQL = SQL + " S.Nota"
        Else
            SQL = SQL + " S.Documento"
        End If
    End If
    If OptTipo(4) = True Then
        DC = "D"
        SQL = SQL + " V.Registro AS Registro," + Chr(13)
        SQL = SQL + " B.Data AS Data," + Chr(13)
        SQL = SQL + " S.Ecf AS Documento," + Chr(13)
        SQL = SQL + " S.Registro AS RegLcto," + Chr(13)
        SQL = SQL + " S.Cfop AS Cfop," + Chr(13)
        SQL = SQL + " V.PisBase AS Base," + Chr(13)
        SQL = SQL + " V.PisImposto AS PisImposto," + Chr(13)
        SQL = SQL + " V.CofinsImposto AS CofinsImposto," + Chr(13)
        SQL = SQL + " V.PisImposto + V.CofinsImposto AS Total," + Chr(13)
        SQL = SQL + " V.ValorContabil AS ValorContabil" + Chr(13)
        SQL = SQL + " FROM LivPisCofins B,LivPisCofinsEcf V,VendaEcf S" + Chr(13)
        SQL = SQL + " WHERE B.Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "B.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "B.Registro") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "S.Registro") + Chr(13)
        SQL = SQL + " AND   B.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   V.Ecf = S.Registro" + Chr(13)
        SQL = SQL + " ORDER BY" + Chr(13)
        SQL = SQL + " V.Ecf," + Chr(13)
        SQL = SQL + " S.Ecf"
    End If
    '****************************************************************************************************************************
    Dim Trib(4) As String
    Trib(1) = "TR"
    Trib(2) = "IS"
    Trib(3) = "ST"
    Trib(4) = "OU"
    '****************************************************************************************************************************
    XTermometro.Min = 0
    XTermometro.Value = XTermometro.Value + 1: DoEvents
    XTermometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            XTermometro.Value = XTermometro.Value + 1: DoEvents
            If OptAnal(1).Value = True Then
                '********************************************************************************************************************
                Ms = " REGISTRO     DATA    DOCUMENTO  REG.LCTO CFOP              BASE            PIS         COFINS          TOTAL   VALOR CONTABIL"
                ListaRel.AddItem (Ms)
                Ms = String(246, "-"): ListaRel.AddItem (Ms)
                '********************************************************************************************************************
            End If
            If OptAnal(2).Value = False Then
                Ms = TblCons("Registro") + " "
                Ms = Ms + Format(TblCons("Data"), "DD/MM/YYYY") + " "
                Ms = Ms + MLeftSt(TblCons("Documento"), 10) + " "
                Ms = Ms + TblCons("RegLcto") + " "
                Ms = Ms + TblCons("Cfop") + " "
                Ms = Ms + PFormat(TblCons("Base"), "9.999.999.99#,##") + DC
                Ms = Ms + PFormat(TblCons("PisImposto"), "999.999.99#,##") + DC
                Ms = Ms + PFormat(TblCons("CofinsImposto"), "999.999.99#,##") + DC
                Ms = Ms + PFormat(TblCons("Total"), "999.999.99#,##") + DC
                Ms = Ms + PFormat(TblCons("ValorContabil"), "9.999.999.99#,##") + DC
                ListaRel.AddItem (Ms)
            End If
            '********************************************************************************************************************
            If DC = "C" Then Mult = 1 Else Mult = -1
            TotalBaseApur = TotalBaseApur + TblCons("Base") * Mult
            TotalPisApur = TotalPisApur + TblCons("PisImposto") * Mult
            TotalCofinsApur = TotalCofinsApur + TblCons("CofinsImposto") * Mult
            TotalTotalApur = TotalTotalApur + TblCons("Total") * Mult
            TotalValorContabilApur = TotalValorContabilApur + TblCons("ValorContabil") * Mult
            '********************************************************************************************************************
            If OptAnal(1).Value = True Or OptAnal(2).Value = True Then
                If OptAnal(1).Value = True Then
                    If OptTipo(0) = True Or OptTipo(3) = True Then
                        SQL = " SELECT F.Codigo AS Codigo," + Chr(13)
                        If UsuarioBanco = "ORACLE" Then
                            SQL = SQL + "      TRIM(TO_CHAR(NVL(REPLACE(REPLACE(REPLACE(F.CnpjCpf,'.',''),'-',''),'/',''),0),'00000000000000')) AS CnpjCpf," + Chr(13)
                        End If
                        If UsuarioBanco = "PG" Then
                            SQL = SQL + "      F.CnpjCpf AS CnpjCpf," + Chr(13)
                        End If
                        SQL = SQL + " F.IeRg AS IeRg," + Chr(13)
                        SQL = SQL + " F.Razao AS Razao," + Chr(13)
                        SQL = SQL + " F.CEP," + Chr(13)
                        SQL = SQL + " F.Endereco AS Endereco," + Chr(13)
                        SQL = SQL + " C.Nome AS Cidade," + Chr(13)
                        SQL = SQL + " C.UF AS UF," + Chr(13)
                        SQL = SQL + " F.CreditoIcms AS CreditoIcms," + Chr(13)
                        SQL = SQL + " F.CreditoIpi AS CreditoIpi," + Chr(13)
                        SQL = SQL + " F.CreditoPis AS CreditoPis," + Chr(13)
                        SQL = SQL + " F.CreditoCofins AS CreditoCofins," + Chr(13)
                        SQL = SQL + " F.CreditoBasePis AS CreditoBasePis," + Chr(13)
                        SQL = SQL + " F.CreditoBaseCofins AS CreditoBaseCofins" + Chr(13)
                        SQL = SQL + " FROM CadFornecedor F,Cep C" + Chr(13)
                        SQL = SQL + " WHERE C.Codigo = F.Cep" + Chr(13)
                        SQL = SQL + " AND   F.Codigo IN (" + Chr(13)
                        If OptTipo(0) = True Then
                            SQL = SQL + "                    SELECT DocumentoEmitente FROM EstGems" + Chr(13)
                            SQL = SQL + "                    WHERE Registro = " + MSqlStr(TblCons("RegLcto")) + Chr(13)
                            SQL = SQL + "                   )" + Chr(13) + Chr(13)
                        End If
                        If OptTipo(3) = True Then
                            SQL = SQL + "                    SELECT A.Codigo FROM CadFornecedor A,CadDestinatario B,VendaPedido C" + Chr(13)
                            SQL = SQL + "                    WHERE A.CnpjCpf = B.CnpjCpf" + Chr(13)
                            SQL = SQL + "                    AND   B.Codigo = C.Destinatario" + Chr(13)
                            SQL = SQL + "                    AND   C.Registro = " + MSqlStr(TblCons("RegLcto")) + Chr(13)
                            SQL = SQL + "                   )" + Chr(13)
                        End If
                        '************************************************************************************************************
                        Set TblConsForn = AbreTabela.SqlSELECT(SQL)
                        '************************************************************************************************************
                        Ms = String(246, "-"): ListaRel.AddItem (Ms)
                        Ms = "          FORNECEDOR  CNPJCPF        IERG                 RAZAO                                         CEP      ENDERECO                       CIDADE                         UF ICMS IPI PIS COFINS BASEPIS BASECOFINS"
                        ListaRel.AddItem (Ms)
                        '************************************************************************************************************
                        Ms = "            " + TblConsForn("Codigo") + "   "
                        Ms = Ms + TblConsForn("CnpjCpf") + " "
                        Ms = Ms + MLeftSt(TblConsForn("IeRg"), 20) + " "
                        Ms = Ms + MLeftSt(TblConsForn("Razao"), 45) + " "
                        Ms = Ms + TblConsForn("Cep") + " "
                        Ms = Ms + MLeftSt(TblConsForn("Endereco"), 30) + " "
                        Ms = Ms + MLeftSt(TblConsForn("Cidade"), 30) + " "
                        Ms = Ms + TblConsForn("UF") + "  "
                        Ms = Ms + TblConsForn("CreditoIcms") + "    "
                        Ms = Ms + TblConsForn("CreditoIpi") + "   "
                        Ms = Ms + TblConsForn("CreditoPis") + "    "
                        Ms = Ms + TblConsForn("CreditoCofins") + "     "
                        Ms = Ms + PFormat(TblConsForn("CreditoBasePis"), "99#,##") + "     "
                        Ms = Ms + PFormat(TblConsForn("CreditoBaseCofins"), "99#,##")
                        ListaRel.AddItem (Ms)
                        '************************************************************************************************************
                        Set TblConsForn = Nothing
                        '************************************************************************************************************
                    End If
                    Ms = String(246, "-"): ListaRel.AddItem (Ms)
                End If
                '************************************************************************************************************
                SQL = " SELECT" + Chr(13)
                SQL = SQL + " I.Produto,I.Quantidade,I.Total,I.Cfop AS Cfop,I.CstPis AS Cst,L.Tipo,I.AliquotaPis,I.AliquotaCofins,I.PisBase,I.Pis,I.Cofins" + Chr(13)
                SQL = SQL + " FROM " + TabItem + " I , LivSTributariaPisCofins L" + Chr(13)
                SQL = SQL + " WHERE I.Registro = " + MSqlStr(TblCons("RegLcto")) + Chr(13)
                SQL = SQL + " AND   I.CstPis = L.Codigo" + Chr(13)
                SQL = SQL + " ORDER BY I.Produto" + Chr(13)
                '************************************************************************************************************
                Set TblConsItem = AbreTabela.SqlSELECT(SQL)
                '************************************************************************************************************
                If Not (TblConsItem.EOF) Then
                    TblConsItem.MoveFirst
                    '********************************************************************************************************
                    If OptAnal(1).Value = True Then
                        Ms = "    PRODUTO     QUANTIDADE     TOTAL NOME                                     UN NCM      EAN          CFOP CST TRIB        BASE  % PIS          PIS %COFINS      COFINS DEPT  DECR   SIT     ICMS    REDUCAO        IPI  GRUPO"
                        ListaRel.AddItem (Ms)
                    End If
                    '********************************************************************************************************
                    While Not (TblConsItem.EOF)
                        SQL = " SELECT" + Chr(13)
                        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
                        SQL = SQL + " P.Nome AS Nome," + Chr(13)
                        SQL = SQL + " P.Unidade AS Unidade," + Chr(13)
                        SQL = SQL + " P.Dip AS Ncm," + Chr(13)
                        SQL = SQL + " P.Ean AS Ean," + Chr(13)
                       'SQL = SQL + " P.CreditoPis AS CreditoPis," + Chr(13)
                       'SQL = SQL + " P.CreditoPisPer AS CreditoPisPer," + Chr(13)
                       'SQL = SQL + " P.CreditoCofins AS CreditoCofins," + Chr(13)
                       'SQL = SQL + " P.CreditoCofinsPer AS CreditoCofinsPer," + Chr(13)
                        SQL = SQL + " P.Departamento AS Departamento," + Chr(13)
                        SQL = SQL + " P.Decreto AS Decreto," + Chr(13)
                        SQL = SQL + " P.Situacao AS Situacao," + Chr(13)
                        SQL = SQL + " P.SintegraIcm AS SintegraIcm," + Chr(13)
                        SQL = SQL + " P.SintegraReducao AS SintegraReducao," + Chr(13)
                        SQL = SQL + " P.SintegraIpi AS SintegraIpi," + Chr(13)
                        SQL = SQL + " P.Grupo AS Grupo," + Chr(13)
                        SQL = SQL + " G.Nome AS GrupoNome" + Chr(13)
                        SQL = SQL + " FROM CadProduto P,CadProdutoGrupo G" + Chr(13)
                        SQL = SQL + " WHERE G.Codigo = P.Grupo" + Chr(13)
                        SQL = SQL + " AND   P.Codigo = " + MSqlStr(TblConsItem("Produto"))
                        '****************************************************************************************************
                        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
                        '****************************************************************************************************
                        If OptAnal(1).Value = True Then
                            Ms = "    " + TblConsProd("Codigo") + "   "
                            Ms = Ms + PFormat(TblConsItem("Quantidade"), "9999#,####")
                            Ms = Ms + PFormat(TblConsItem("Total"), "99999.99#,##") + " "
                            Ms = Ms + MLeftSt(TblConsProd("Nome"), 40) + " "
                            Ms = Ms + TblConsProd("Unidade") + " "
                            Ms = Ms + TblConsProd("Ncm") + " "
                            Ms = Ms + TblConsProd("Ean") + " "
                            Ms = Ms + MLeftSt(TblConsItem("Cfop"), 5)
                            Ms = Ms + MLeftSt(TblConsItem("Cst"), 4)
                            Ms = Ms + TblConsItem("Tipo") + " "
                            Ms = Ms + PFormat(TblConsItem("PisBase"), "99999.99#,##") + " "
                            Ms = Ms + PFormat(TblConsItem("AliquotaPis"), "#,####") + " "
                            Ms = Ms + PFormat(TblConsItem("Pis"), "99999.99#,##") + " "
                            Ms = Ms + PFormat(TblConsItem("AliquotaCofins"), "#,####") + " "
                            Ms = Ms + PFormat(TblConsItem("Cofins"), "99999.99#,##") + " "
                            Ms = Ms + MLeftSt(TblConsProd("Departamento"), 4) + "  "
                            Ms = Ms + TblConsProd("Decreto") + "   "
                            Ms = Ms + TblConsProd("Situacao") + "   "
                            Ms = Ms + PFormat(TblConsProd("SintegraIcm"), "99#,##") + "     "
                            Ms = Ms + PFormat(TblConsProd("SintegraReducao"), "99#,##") + "     "
                            Ms = Ms + PFormat(TblConsProd("SintegraIpi"), "99#,##") + "  "
                            Ms = Ms + TblConsProd("Grupo") + "-"
                            Ms = Ms + MLeftSt(TblConsProd("GrupoNome"), 27)
                            ListaRel.AddItem (Ms)
                        End If
                        If OptAnal(2).Value = True Then
                            Ms = MLeftSt(TblConsProd("Nome"), 40) + " "
                            Ms = Ms + "    " + TblConsProd("Codigo") + "   "
                            Ms = Ms + PFormat(TblConsItem("Quantidade"), "9999#,####")
                            Ms = Ms + PFormat(TblConsItem("Total"), "99999.99#,##") + " "
                            Ms = Ms + TblConsProd("Unidade") + " "
                            Ms = Ms + TblConsProd("Ncm") + " "
                            Ms = Ms + TblConsProd("Ean") + " "
                            Ms = Ms + MLeftSt(TblConsItem("Cfop"), 5)
                            Ms = Ms + MLeftSt(TblConsItem("Cst"), 4)
                            Ms = Ms + TblConsItem("Tipo") + " "
                            Ms = Ms + PFormat(TblConsItem("PisBase"), "99999.99#,##") + " "
                            Ms = Ms + PFormat(TblConsItem("AliquotaPis"), "#,####") + " "
                            Ms = Ms + PFormat(TblConsItem("Pis"), "99999.99#,##") + " "
                            Ms = Ms + PFormat(TblConsItem("AliquotaCofins"), "#,####") + " "
                            Ms = Ms + PFormat(TblConsItem("Cofins"), "99999.99#,##") + " "
                            Ms = Ms + MLeftSt(TblConsProd("Departamento"), 4) + "  "
                            Ms = Ms + TblConsProd("Decreto") + "   "
                            Ms = Ms + TblConsProd("Situacao") + "   "
                            Ms = Ms + PFormat(TblConsProd("SintegraIcm"), "99#,##") + "     "
                            Ms = Ms + PFormat(TblConsProd("SintegraReducao"), "99#,##") + "     "
                            Ms = Ms + PFormat(TblConsProd("SintegraIpi"), "99#,##") + "  "
                            Ms = Ms + TblConsProd("Grupo") + "-"
                            Ms = Ms + MLeftSt(TblConsProd("GrupoNome"), 27)
                            ListaRelSort.AddItem (Ms)
                        End If
                        '****************************************************************************************************
                        Set TblConsProd = Nothing
                        '****************************************************************************************************
                        TblConsItem.MoveNext
                    Wend
                End If
                If OptAnal(1).Value = True Then
                    Ms = String(246, "#"): ListaRel.AddItem (Ms)
                End If
                '************************************************************************************************************
            End If
            TblCons.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If OptAnal(2).Value = True Then
        Ms = "    PRODUTO                                  CODIGO    QUANTIDADE      TOTAL  UN NCM      EAN          CFOP CST TRIB        BASE  % PIS          PIS %COFINS      COFINS DEPT  DECR   SIT     ICMS    REDUCAO        IPI  GRUPO"
        ListaRelSort.AddItem (Ms)
    End If
    '****************************************************************************************************************************
    XTermometro.Value = XTermometro.Value + 1: DoEvents
    If OptAnal(1).Value = True Or OptAnal(2).Value = True Then
        '********************************************************************************************************************
        Ms = Chr(120) + "                                                           BASE            PIS         COFINS          TOTAL     VALOR CONTABIL"
        If OptAnal(2).Value = False Then ListaRel.AddItem (Ms) Else ListaRelSort.AddItem (Ms)
        Ms = Chr(121) + String(245, "-")
        If OptAnal(2).Value = False Then ListaRel.AddItem (Ms) Else ListaRelSort.AddItem (Ms)
        '********************************************************************************************************************
    Else
        Ms = String(246, " "): ListaRel.AddItem (Ms)
    End If
    Ms = Chr(122) + "                                 T O T A L    "
    Ms = Ms + PFormat(Abs(TotalBaseApur), "9.999.999.99#,##") + MDC(TotalBaseApur)
    Ms = Ms + PFormat(Abs(TotalPisApur), "999.999.99#,##") + MDC(TotalPisApur)
    Ms = Ms + PFormat(Abs(TotalCofinsApur), "999.999.99#,##") + MDC(TotalCofinsApur)
    Ms = Ms + PFormat(Abs(TotalTotalApur), "999.999.99#,##") + MDC(TotalPisApur + TotalCofinsApur)
    Ms = Ms + PFormat(Abs(TotalValorContabilApur), "9.999.999.99#,##") + MDC(TotalValorContabilApur)
    If OptAnal(2).Value = False Then ListaRel.AddItem (Ms) Else ListaRelSort.AddItem (Ms)
    '****************************************************************************************************************************
    Ms = String(246, "*"): ListaRel.AddItem (Ms)
    '****************************************************************************************************************************
    XTermometro.Visible = False
    '****************************************************************************************************************************
    If OptAnal(2).Value = True Then
        For A = 0 To ListaRelSort.ListCount - 1
            ListaRel.AddItem (ListaRelSort.List(A))
        Next A
    End If
    '****************************************************************************************************************************
    ListaRel.Visible = True
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdFiltrar_Click()
    If CmdLista(33).Enabled = False Then Exit Sub
    CmdLista_Click (33)
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdDetalhar_Click()
    FrmLivPis.Show
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    Open "C:\LINNER\VIDEO" For Output As #1
    For A = 0 To ListaRel.ListCount - 1
        Print #1, ListaRel.List(A)
    Next A
    Close
    Screen.MousePointer = 0
    FrmReadMe.Show
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub


