VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivEstMod7 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação do Livro Fiscal Modelo 7 de Estoques Fiscais"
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
   Icon            =   "FrmLivEstMod7.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   0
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
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   150
         Picture         =   "FrmLivEstMod7.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4300
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   150
         Picture         =   "FrmLivEstMod7.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2650
         Picture         =   "FrmLivEstMod7.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   22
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
         Height          =   1890
         Left            =   150
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4300
         _Version        =   65536
         _ExtentX        =   7585
         _ExtentY        =   3334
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
            Height          =   1380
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
         TabIndex        =   15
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
            Index           =   13
            Left            =   6400
            Picture         =   "FrmLivEstMod7.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   20
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6075
            Picture         =   "FrmLivEstMod7.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5750
            Picture         =   "FrmLivEstMod7.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   18
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   5100
            Index           =   1
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   17
            Top             =   480
            Width           =   6690
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmLivEstMod7.frx":2906
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivEstMod7.frx":31D0
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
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
            TabIndex        =   16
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
            TabIndex        =   23
            Top             =   5800
            Width           =   6700
         End
      End
      Begin Threed.SSFrame FraFiltro 
         Height          =   1635
         Left            =   150
         TabIndex        =   3
         Top             =   3150
         Width           =   4305
         _Version        =   65536
         _ExtentX        =   7594
         _ExtentY        =   2884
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
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1150
            MaxLength       =   10
            TabIndex        =   5
            Top             =   400
            Width           =   1300
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2880
            MaxLength       =   10
            TabIndex        =   7
            Top             =   400
            Width           =   1300
         End
         Begin VB.TextBox TxtUltPagina 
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
            Left            =   3600
            MaxLength       =   10
            TabIndex        =   13
            Top             =   1200
            Width           =   600
         End
         Begin VB.TextBox TxtRegMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3000
            MaxLength       =   8
            TabIndex        =   11
            Top             =   800
            Width           =   1200
         End
         Begin VB.TextBox TxtRegMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1150
            MaxLength       =   8
            TabIndex        =   9
            Top             =   800
            Width           =   1200
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "Período : "
            Height          =   210
            Left            =   150
            TabIndex        =   4
            Top             =   400
            Width           =   675
         End
         Begin VB.Label LblDataA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2580
            TabIndex        =   6
            Top             =   400
            Width           =   120
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Próxima Pagina :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   150
            TabIndex        =   12
            Top             =   1200
            Width           =   1350
         End
         Begin VB.Label LblRegistro 
            AutoSize        =   -1  'True
            Caption         =   "Produtos :"
            Height          =   210
            Left            =   150
            TabIndex        =   8
            Top             =   800
            Width           =   735
         End
         Begin VB.Label LblRegistroA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2580
            TabIndex        =   10
            Top             =   800
            Width           =   120
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   150
         Top             =   4920
         Visible         =   0   'False
         Width           =   4300
         _ExtentX        =   7594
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
         Picture         =   "FrmLivEstMod7.frx":3A9A
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "FrmLivEstMod7"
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
Dim DatMin As String
Dim DatMax As String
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
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    TxtDatMin = MDataPri(TblWorkEmp("Data"))
    TxtDatMax = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Registro":  LstTam(LstMax) = 8
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Min(Data) AS Resultado FROM LivEstInv " + Chr(13)
    SQL = SQL + " WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegMin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Data) AS Resultado FROM LivEstInv " + Chr(13)
    SQL = SQL + " WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegMax = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Min(Registro) AS Resultado FROM LivEstInv " + Chr(13)
    SQL = SQL + " WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegMin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Resultado FROM LivEstInv " + Chr(13)
    SQL = SQL + " WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegMax = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    TxtUltPagina = "1"
    '****************************************************************************************************************************
    TxtDatMin.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    '****************************************************************************************************************************
    Open Arq For Output As #1
    '****************************************************************************************************************************
    Print #1, Left("Titulo" + Space(40), 40) + "NomedoRpt"
    Print #1, Left("Modelo 7 - Completo" + Space(40), 40) + "LivEstMod7.Rpt"
    Print #1, Left("Modelo 7 - Inventário" + Space(40), 40) + "LivEstMod7Inv.Rpt"
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
    Close #1
    '****************************************************************************************************************************
End Sub
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
Private Sub TxtDatMin_GotFocus()
    If TxtDatMin = "" Or Val(TxtDatMin) = 0 Then
        TxtDatMin = CStr(TblWorkEmp("DataMin"))
    End If
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
    TxtDatMin.BackColor = &H80000016
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDatMin_LostFocus()
    TxtDatMin.BackColor = &H80000005
    If Len(TxtDatMin) <> 0 Then
        Set Foco = Me.TxtDatMin
        MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
    End If
    LimpaLista (0)
End Sub
'*********************************************************************************************************************************
Private Sub TxtDatMax_GotFocus()
    If TxtDatMax = "" Or Val(TxtDatMax) = 0 Then
        TxtDatMax = CStr(TblWorkEmp("DataMax"))
    End If
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
    TxtDatMax.BackColor = &H80000016
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDatMax_LostFocus()
    TxtDatMax.BackColor = &H80000005
    If Len(TxtDatMax) <> 0 Then
        Set Foco = Me.TxtDatMax
        MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
    End If
    LimpaLista (0)
End Sub
'*********************************************************************************************************************************
Private Sub TxtRegMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtRegMin.SelStart = 0
    TxtRegMin.SelLength = Len(TxtRegMin)
    TxtRegMin.BackColor = &H80000016
End Sub
Private Sub TxtRegMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegMin = ""
        FocoPoint = True
        Set Foco = Me.TxtRegMin
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegMin_LostFocus()
    '****************************************************************************************************************************
    If TxtRegMin <> "" Then
        MascTip = "########": MascCpo = TxtRegMin: Mascara: TxtRegMin = MascRet
    End If
    '****************************************************************************************************************************
    TxtRegMin.BackColor = &H80000005
    MensStatusBar ""
    LimpaLista (0)
End Sub
'*********************************************************************************************************************************
Private Sub TxtRegMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtRegMax.SelStart = 0
    TxtRegMax.SelLength = Len(TxtRegMax)
    TxtRegMax.BackColor = &H80000016
End Sub
Private Sub TxtRegMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegMax = ""
        FocoPoint = True
        Set Foco = Me.TxtRegMax
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegMax_LostFocus()
    '****************************************************************************************************************************
    If TxtRegMax <> "" Then
        MascTip = "#######": MascCpo = TxtRegMax: Mascara: TxtRegMax = MascRet
    End If
    '****************************************************************************************************************************
    TxtRegMax.BackColor = &H80000005
    MensStatusBar ""
    LimpaLista (0)
End Sub
Private Sub TxtUltPagina_GotFocus()
    TxtUltPagina.SelStart = 0
    TxtUltPagina.SelLength = Len(TxtUltPagina)
End Sub
'*********************************************************************************************************************************
Private Sub TxtUltPagina_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltPagina_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Menu\Menu.Vbp")) Then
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
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " Registro AS Codigo," + Chr(13)
    SQL = SQL + " TO_CHAR(DATA,'RRRR/MM/DD')||' '||Observacao AS Nome" + Chr(13)
    SQL = SQL + " FROM  LivEstInv" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + " AND   Registro " + MSqlStrBt(TxtRegMin, TxtRegMax) + Chr(13)
    SQL = SQL + " AND   Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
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
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '****************************************************************************************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Function
'********************************************************************************************************************************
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
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " DataBase      DATE        ," + Chr(13)
    SQL = SQL + " UltPagina     NUMBER(5)   " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    '*********************************************** WorkEmpObs *************************************************************
    '************************************************************************************************************************
    For A = 1 To LstMax
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
        SQL = SQL + " (Empresa,DataBase,UltPagina)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + " " + MSqlNum(Val(TxtUltPagina) - 1) + Chr(13)
        SQL = SQL + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivEstInvItemRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEstInvItemRel (" + Chr(13)
    SQL = SQL + " Registro     VARCHAR2 (8)  ," + Chr(13)
    SQL = SQL + " InvMesTp     VARCHAR2 (1)  ," + Chr(13)
    SQL = SQL + " Data         DATE          ," + Chr(13)
    SQL = SQL + " Observacao   VARCHAR2 (100)," + Chr(13)
    SQL = SQL + " Empresa      VARCHAR2 (2)  ," + Chr(13)
    SQL = SQL + " Produto      VARCHAR2 (7)  ," + Chr(13)
    SQL = SQL + " Ncm          VARCHAR2 (8)  ," + Chr(13)
    SQL = SQL + " Nome         VARCHAR2 (128)," + Chr(13)
    SQL = SQL + " Unidade      VARCHAR2 (2)  ," + Chr(13)
    SQL = SQL + " Situacao     VARCHAR2 (3)  ," + Chr(13)
    SQL = SQL + " Tributacao   VARCHAR2 (3)  ," + Chr(13)
    SQL = SQL + " Quantidade   NUMBER (10,3) ," + Chr(13)
    SQL = SQL + " Unitario     NUMBER (16,4) ," + Chr(13)
    SQL = SQL + " Total        NUMBER (16,4) ," + Chr(13)
    SQL = SQL + " IcmsDeb      NUMBER (16,4) ," + Chr(13)
    SQL = SQL + " IcmsCre      NUMBER (16,4) ," + Chr(13)
    SQL = SQL + " ImpostoRenda NUMBER (16,4) ," + Chr(13)
    SQL = SQL + " IcmsSt       NUMBER (16,4) ," + Chr(13)
    SQL = SQL + " Pis          NUMBER (16,4) ," + Chr(13)
    SQL = SQL + " CoFins       NUMBER (16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivEstInvItemRel" + Chr(13)
    SQL = SQL + "  SELECT L.Registro , " + Chr(13)
    SQL = SQL + "         L.InvMesTp , " + Chr(13)
    SQL = SQL + "         L.Data , " + Chr(13)
    SQL = SQL + "         L.Observacao , " + Chr(13)
    SQL = SQL + "         L.Empresa , " + Chr(13)
    SQL = SQL + "         I.Produto , " + Chr(13)
    SQL = SQL + "         P.Dip , " + Chr(13)
    SQL = SQL + "         P.NomeComplementar AS Nome , " + Chr(13)
    SQL = SQL + "         P.Unidade , " + Chr(13)
    SQL = SQL + "         P.Situacao , " + Chr(13)
    SQL = SQL + "         S.Tipo AS Tributacao , " + Chr(13)
    SQL = SQL + "         I.Quantidade , " + Chr(13)
    SQL = SQL + "         I.Unitario , " + Chr(13)
    SQL = SQL + "         I.Total , " + Chr(13)
    SQL = SQL + "         I.IcmsDeb , " + Chr(13)
    SQL = SQL + "         I.IcmsCre , " + Chr(13)
    SQL = SQL + "         I.ImpostoRenda , " + Chr(13)
    SQL = SQL + "         I.IcmsSt , " + Chr(13)
    SQL = SQL + "         FC_PIS (L.Empresa,I.Produto,L.Data) * I.Total AS Pis , " + Chr(13)
    SQL = SQL + "         FC_COFINS (L.Empresa,I.Produto,L.Data) * I.Total AS Cofins "
    SQL = SQL + "  FROM LivEstInv L , " + Chr(13)
    SQL = SQL + "       LivEstInvItem I , " + Chr(13)
    SQL = SQL + "       CadProduto P," + Chr(13)
    SQL = SQL + "       LivSTributaria S" + Chr(13)
    SQL = SQL + "  WHERE L.Registro = I.Registro" + Chr(13)
    SQL = SQL + "  AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "  AND   P.Situacao = S.Codigo" + Chr(13)
    SQL = SQL + "  AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "  AND   L.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
    SQL = SQL + "  AND   L.Registro  " + MSqlStrBt(TxtRegMin, TxtRegMax) + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "L.Registro") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivEstInvItemRel_Reg ON " + "T" + UsuarioCodigo + "_LivEstInvItemRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)) = UCase("LivEstMod7Nori") Then
        '************************************************************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_CadProdutoEstoqueRel"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_CadProdutoEstoqueRel AS" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " I.Registro   AS Registro," + Chr(13)
        SQL = SQL + " L.Empresa    AS Empresa," + Chr(13)
        SQL = SQL + " L.Data       AS Data," + Chr(13)
        SQL = SQL + " I.Produto    AS Codigo," + Chr(13)
        SQL = SQL + " P.Nome       AS Nome," + Chr(13)
        SQL = SQL + " P.Unidade    AS Unidade," + Chr(13)
        SQL = SQL + " S.Tipo       AS Tributacao," + Chr(13)
        SQL = SQL + " I.Total      AS Bruto," + Chr(13)
        SQL = SQL + " ROUND(I.Total*P.SintegraIcm /100,2) AS Icms," + Chr(13)
        SQL = SQL + " ROUND(FC_Pis    (L.Empresa,I.Produto,L.Data)*I.Total/100,2) AS Pis," + Chr(13)
        SQL = SQL + " ROUND(FC_Cofins (L.Empresa,I.Produto,L.Data)*I.Total/100,2) AS Cofins," + Chr(13)
        SQL = SQL + " I.Quantidade AS Final," + Chr(13)
        SQL = SQL + " I.Total AS FinalTotal" + Chr(13)
        SQL = SQL + " FROM LivEstInv L," + Chr(13)
        SQL = SQL + "      LivEstInvItem I," + Chr(13)
        SQL = SQL + "      CadProduto P," + Chr(13)
        SQL = SQL + "      LivSTributaria S" + Chr(13)
        SQL = SQL + " WHERE L.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Situacao = S.Codigo" + Chr(13)
        SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   L.Data " + MSqlDatBt(TxtDatMin, TxtDatMax) + Chr(13)
        SQL = SQL + " AND   L.Registro  " + MSqlStrBt(TxtRegMin, TxtRegMax) + Chr(13)
        SQL = SQL + " AND   I.Total > 0" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " UPDATE " + "T" + UsuarioCodigo + "_CadProdutoEstoqueRel SET" + Chr(13)
        SQL = SQL + " FinalTotal = Bruto - Icms - Pis - Cofins "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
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
    If UCase(Rpt) = UCase("LivEstMod7.rpt") Then
        '************************************************************************************************************************
        Sql_LivEstMod7
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivEstMod7Inv.rpt") Then
        '************************************************************************************************************************
        Sql_LivEstMod7Inv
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
Private Sub Sql_LivEstMod7()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Registro," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Data," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Observacao," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Produto," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Nome," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Unidade," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Situacao," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.TributAcao," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Quantidade," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Unitario," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Total," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.IcmsDeb," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.IcmsCre," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.ImpostoRenda," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.IcmsSt," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Pis," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Cofins," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEstInvItemRel LivEstInvItemRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEstInvItemRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEstInvItemRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Registro ASC," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Nome ASC," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Produto ASC" + Chr(13)
End Sub
Private Sub Sql_LivEstMod7Inv()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Registro," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Data," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Observacao," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Produto," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Ncm," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Nome," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Unidade," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Quantidade," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Unitario," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Total," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     WorkEmpObs.UltPagina," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivEstInvItemRel LivEstInvItemRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpObs WorkEmpObs," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivEstInvItemRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivEstInvItemRel.Empresa = WorkEmpObs.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Registro ASC," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Nome ASC," + Chr(13)
    SQL = SQL + "     LivEstInvItemRel.Produto ASC" + Chr(13)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
