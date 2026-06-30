VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivRelSpedPisCofinsCstAn 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Lançamentos Contábeis"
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
   Icon            =   "FrmLivRelSpedPisCofinsCstAn.frx":0000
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
      Begin VB.CheckBox ChkTodas 
         Caption         =   "SAIR TODAS AS CONTAS INCLUSIVE AS SEM MOVIMENTOS"
         Height          =   465
         Left            =   990
         TabIndex        =   30
         Top             =   3060
         Width           =   2775
      End
      Begin VB.Frame FraData 
         Height          =   996
         Left            =   100
         TabIndex        =   3
         Top             =   3840
         Width           =   4400
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   9
            Top             =   600
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3000
            MaxLength       =   10
            TabIndex        =   11
            Top             =   600
            Width           =   1100
         End
         Begin VB.TextBox TxtRegMin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   5
            Top             =   200
            Width           =   1100
         End
         Begin VB.TextBox TxtRegMax 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   3000
            MaxLength       =   10
            TabIndex        =   7
            Top             =   200
            Width           =   1100
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Data:"
            Height          =   195
            Left            =   100
            TabIndex        =   8
            Top             =   600
            Width           =   390
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2500
            TabIndex        =   10
            Top             =   600
            Width           =   105
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Registro :"
            Height          =   216
            Left            =   100
            TabIndex        =   4
            Top             =   200
            Width           =   696
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   192
            Left            =   2500
            TabIndex        =   6
            Top             =   200
            Width           =   108
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   26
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
         Height          =   2850
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   5027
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
         Left            =   4680
         TabIndex        =   13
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
            Height          =   3420
            Index           =   2
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   20
            Top             =   2175
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5760
            Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   21
            ToolTipText     =   "Classificar"
            Top             =   1835
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6090
            Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   1835
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6405
            Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   1835
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5760
            Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   16
            ToolTipText     =   "Classificar"
            Top             =   185
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6090
            Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   185
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   6405
            Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   18
            ToolTipText     =   "Filtrar"
            Top             =   185
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1260
            Index           =   1
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   15
            Top             =   525
            Width           =   6690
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
            TabIndex        =   19
            Top             =   1830
            Width           =   5595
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
            TabIndex        =   14
            Top             =   180
            Width           =   5595
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":4364
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":4C2E
            Stretch         =   -1  'True
            Top             =   5800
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
            TabIndex        =   24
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
         Picture         =   "FrmLivRelSpedPisCofinsCstAn.frx":54F8
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin VB.OptionButton OptDc 
         Caption         =   "Ambos"
         Height          =   228
         Index           =   2
         Left            =   3390
         TabIndex        =   27
         Top             =   3645
         Value           =   -1  'True
         Width           =   960
      End
      Begin VB.OptionButton OptDc 
         Caption         =   "Credite"
         Height          =   228
         Index           =   1
         Left            =   1740
         TabIndex        =   28
         Top             =   3645
         Width           =   990
      End
      Begin VB.OptionButton OptDc 
         Caption         =   "Debite"
         Height          =   228
         Index           =   0
         Left            =   435
         TabIndex        =   29
         Top             =   3645
         Width           =   960
      End
   End
End
Attribute VB_Name = "FrmLivRelSpedPisCofinsCstAn"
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
     Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    TxtDataMin = MDataPri(TblWorkEmp("Data"))
    TxtDataMax = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    TxtRegMin = PSqlMinTab("ContLancamento", "Registro", "WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")))
    TxtRegMax = PSqlMaxTab("ContLancamento", "Registro", "WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")))
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Lote":  LstTam(LstMax) = 6
    LstMax = LstMax + 1: LstNom(LstMax) = "Classificacao":  LstTam(LstMax) = 13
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
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtRegMin_GotFocus()
    TxtRegMin.SelStart = 0
    TxtRegMin.SelLength = Len(TxtRegMin)
    TxtRegMin.BackColor = &H80000016
End Sub
Private Sub TxtRegMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegMin_LostFocus()
    TxtRegMin.BackColor = &H80000005
    If Len(TxtRegMin) <> 0 Then
        MascTip = "##########": MascCpo = TxtRegMin: Mascara: TxtRegMin = MascRet
        LimpaLista (0)
    End If
End Sub
Private Sub TxtRegMax_GotFocus()
    TxtRegMax.SelStart = 0
    TxtRegMax.SelLength = Len(TxtRegMax)
    TxtRegMax.BackColor = &H80000016
End Sub
Private Sub TxtRegMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegMax_LostFocus()
    TxtRegMax.BackColor = &H80000005
    If Len(TxtRegMax) <> 0 Then
        MascTip = "##########": MascCpo = TxtRegMax: Mascara: TxtRegMax = MascRet
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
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
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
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
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub OptLiberado_Click(Index As Integer)
    LimpaLista (0)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "Livro\Livro.vbp")) Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção"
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
        SQL = SQL + " T.Lote AS Codigo" + Chr(13)
        SQL = SQL + " FROM  ContLancamento T" + Chr(13)
        SQL = SQL + " WHERE T.Data BETWEEN " + MsqlDat(TxtDataMin) + " AND " + MsqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   T.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " T.Lote" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = "SELECT Nome" + Chr(13)
                SQL = SQL + " FROM  CadTipoMovimento" + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(Right(TblCons("Codigo"), 3)) + Chr(13)
                Set TblConsTMov = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Or Right(TblCons("Codigo"), 3) = "000" Then
                   Nome = "LANÇAMENTO DIRETO"
                Else
                   Nome = TblConsTMov("Nome")
                End If
                Set TblConsTMov = Nothing
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + Nome + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(Nome) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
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
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Classificacao AS Codigo," + Chr(13)
        SQL = SQL + " V.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  ContLancamento  T,ContPlano V" + Chr(13)
        SQL = SQL + " WHERE T.Data BETWEEN " + MsqlDat(TxtDataMin) + " AND " + MsqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   T.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   T.Debite = V.Redutor" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "T.Lote") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Classificacao," + Chr(13)
        SQL = SQL + " V.Descricao" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " V.Classificacao AS Codigo," + Chr(13)
        SQL = SQL + " V.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  ContLancamento  T,ContPlano V" + Chr(13)
        SQL = SQL + " WHERE T.Data BETWEEN " + MsqlDat(TxtDataMin) + " AND " + MsqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   T.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   T.Credite = V.Redutor" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "T.Lote") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Classificacao," + Chr(13)
        SQL = SQL + " V.Descricao"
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
Private Sub CmdImpOk_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção"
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
    SQL = SQL + " Observacao    VARCHAR2(20)," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Observacao,Filtro)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + AspTip + TblWorkEmp("Empresa") + AspTip + "," + Chr(13)
    SQL = SQL + " " + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("" + LstNom(1) + "") + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(PLstSel("T", Lista(1), LstTam(1), "R", True), 2048)) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Observacao,Filtro)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + AspTip + TblWorkEmp("Empresa") + AspTip + "," + Chr(13)
    SQL = SQL + " " + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("" + LstNom(2) + "") + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(PLstSel("T", Lista(2), LstTam(2), "R", True), 2048)) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela Temporária ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    If OptDc(0).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " L.Registro as Registro ," + Chr(13)
        SQL = SQL + " L.Empresa as Empresa ," + Chr(13)
        SQL = SQL + " L.Data as Data ," + Chr(13)
        SQL = SQL + " L.Lote as Lote ," + Chr(13)
        SQL = SQL + " L.Debite  AS Redutor," + Chr(13)
        SQL = SQL + " D.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + " DECODE(L.Debite,'00000-0','',D.Descricao) AS Descricao ," + Chr(13)
        SQL = SQL + " DECODE(L.Debite,'00000-0',0,L.Valor)* -1 AS Valor," + Chr(13)
        SQL = SQL + " L.Debite  AS Debite ," + Chr(13)
        SQL = SQL + " D.Classificacao  AS ClassificacaoDebite ," + Chr(13)
        SQL = SQL + " DECODE(L.Debite,'00000-0','',D.Descricao) AS DescricaoDebite ," + Chr(13)
        SQL = SQL + " DECODE(L.Debite,'00000-0',0,L.Valor) AS VrDebite ," + Chr(13)
        SQL = SQL + " L.Credite  AS Credite ," + Chr(13)
        SQL = SQL + " C.Classificacao  AS ClassificacaoCredite ," + Chr(13)
        SQL = SQL + " DECODE(L.Credite,'00000-0','',C.Descricao) AS DescricaoCredite ," + Chr(13)
        SQL = SQL + " DECODE(L.Credite,'00000-0',0,L.Valor) AS VrCredite ," + Chr(13)
        SQL = SQL + " L.Historico AS Historico" + Chr(13)
        SQL = SQL + " FROM  ContLancamento L,ContPlano D,ContPlano C" + Chr(13)
        SQL = SQL + " WHERE L.Debite = D.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Credite = C.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = C.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Data BETWEEN " + MsqlDat(TxtDataMin) + " AND " + MsqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   L.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "L.Lote") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "D.Classificacao") + Chr(13)
    End If
    If OptDc(2).Value = True Then
        SQL = SQL + " UNION ALL" + Chr(13)
    End If
    If OptDc(1).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " L.Registro as Registro ," + Chr(13)
        SQL = SQL + " L.Empresa as Empresa ," + Chr(13)
        SQL = SQL + " L.Data as Data ," + Chr(13)
        SQL = SQL + " L.Lote as Lote ," + Chr(13)
        SQL = SQL + " L.Credite  AS Redutor," + Chr(13)
        SQL = SQL + " C.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + " DECODE(L.Credite,'00000-0','',D.Descricao) AS Descricao ," + Chr(13)
        SQL = SQL + " DECODE(L.Credite,'00000-0',0,L.Valor) AS Valor," + Chr(13)
        SQL = SQL + " L.Debite  AS Debite ," + Chr(13)
        SQL = SQL + " D.Classificacao  AS ClassificacaoDebite ," + Chr(13)
        SQL = SQL + " DECODE(L.Debite,'00000-0','',D.Descricao) AS DescricaoDebite ," + Chr(13)
        SQL = SQL + " DECODE(L.Debite,'00000-0',0,L.Valor) AS VrDebite ," + Chr(13)
        SQL = SQL + " L.Credite  AS Credite ," + Chr(13)
        SQL = SQL + " C.Classificacao  AS ClassificacaoCredite ," + Chr(13)
        SQL = SQL + " DECODE(L.Credite,'00000-0','',C.Descricao) AS DescricaoCredite ," + Chr(13)
        SQL = SQL + " DECODE(L.Credite,'00000-0',0,L.Valor) AS VrCredite ," + Chr(13)
        SQL = SQL + " L.Historico AS Historico" + Chr(13)
        SQL = SQL + " FROM  ContLancamento L,ContPlano D,ContPlano C" + Chr(13)
        SQL = SQL + " WHERE L.Debite = D.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Credite = C.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = C.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Data BETWEEN " + MsqlDat(TxtDataMin) + " AND " + MsqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   L.Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
        SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "L.Lote") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "C.Classificacao") + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (Redutor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classificacao ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ClassificacaoDebite ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (ClassificacaoDebite) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ClassificacaoCredite ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (ClassificacaoCredite) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_ContLancamentoRel (Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela de Vinculos ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoVinculoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoVinculoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " *" + Chr(13)
    SQL = SQL + " FROM  ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + " WHERE (V.Registro,V.Empresa) IN (SELECT Registro,Empresa FROM " + "T" + UsuarioCodigo + "_ContLancamentoRel)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_ContLancamentoVinculoRel (Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela de C.Custos ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCustoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCustoRel" + Chr(13)
    SQL = SQL + " NOLOGGING AS" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " L.Registro AS Registro ," + Chr(13)
    SQL = SQL + " L.Empresa AS Empresa ," + Chr(13)
    SQL = SQL + " C.CCusto AS CCusto," + Chr(13)
    SQL = SQL + " C.DC AS DC," + Chr(13)
    SQL = SQL + " D.Nome   AS Nome  ," + Chr(13)
    SQL = SQL + " CASE WHEN C.Dc = 'D' THEN" + Chr(13)
    SQL = SQL + "      C.Valor" + Chr(13)
    SQL = SQL + " ELSE"
    SQL = SQL + "      0" + Chr(13)
    SQL = SQL + " END AS VrDebite," + Chr(13)
    SQL = SQL + " CASE WHEN C.Dc = 'C' THEN" + Chr(13)
    SQL = SQL + "      C.Valor" + Chr(13)
    SQL = SQL + " ELSE" + Chr(13)
    SQL = SQL + "      0" + Chr(13)
    SQL = SQL + " END AS VrCredite" + Chr(13)
    SQL = SQL + " FROM ContLancamento L,ContLancamentoCCusto C ,CadCCusto D" + Chr(13)
    SQL = SQL + " WHERE L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
    SQL = SQL + " AND   C.CCusto  = D.Codigo" + Chr(13)
    SQL = SQL + " AND  (L.Registro,L.Empresa) IN (SELECT Registro,Empresa FROM " + "T" + UsuarioCodigo + "_ContLancamentoRel)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_ContLancamentoCCustoRel (Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela de C.Custos ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCRel" + Chr(13)
    SQL = SQL + " NOLOGGING AS" + Chr(13)
    If OptDc(0).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " L.Registro       AS Registro ," + Chr(13)
        SQL = SQL + " L.Empresa        AS Empresa ," + Chr(13)
        SQL = SQL + " L.Data           AS Data ," + Chr(13)
        SQL = SQL + " L.Lote           AS Lote," + Chr(13)
        SQL = SQL + " L.Debite         AS Partida," + Chr(13)
        SQL = SQL + " D.Classificacao  AS ClassificacaoPartida," + Chr(13)
        SQL = SQL + " D.Descricao      AS DescricaoPartida," + Chr(13)
        SQL = SQL + " L.Credite        AS CPartida," + Chr(13)
        SQL = SQL + " C.Classificacao  AS ClassificacaoCPartida," + Chr(13)
        SQL = SQL + " C.Descricao      AS DescricaoCPartida," + Chr(13)
        SQL = SQL + " L.Historico      AS Historico," + Chr(13)
        SQL = SQL + " -L.Valor         AS ValorPartida," + Chr(13)
        SQL = SQL + " L.Valor          AS ValorCPartida," + Chr(13)
        SQL = SQL + " L.TipoMovimento  AS TipoMovimento," + Chr(13)
        SQL = SQL + " V.CCusto AS CCusto," + Chr(13)
        SQL = SQL + " W.Nome AS CCustoNome," + Chr(13)
        SQL = SQL + " CASE WHEN V.DC = 'D' THEN" + Chr(13)
        SQL = SQL + "      V.Valor" + Chr(13)
        SQL = SQL + " ELSE"
        SQL = SQL + "      0" + Chr(13)
        SQL = SQL + " END AS VrDebite," + Chr(13)
        SQL = SQL + " CASE WHEN V.DC = 'C' THEN" + Chr(13)
        SQL = SQL + "      V.Valor" + Chr(13)
        SQL = SQL + " ELSE" + Chr(13)
        SQL = SQL + "      0" + Chr(13)
        SQL = SQL + " END AS VrCredite" + Chr(13)
        SQL = SQL + " FROM ContLancamento L,ContLancamentoCCusto V,ContPlano D,ContPlano C,CadCCusto W" + Chr(13)
        SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   L.Empresa  = V.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Debite   = D.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa  = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Credite  = C.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
        SQL = SQL + " AND   V.CCusto   = W.Codigo" + Chr(13)
        SQL = SQL + " AND  (L.Registro,L.Empresa) IN (SELECT Registro,Empresa FROM " + "T" + UsuarioCodigo + "_ContLancamentoRel)" + Chr(13)
        SQL = SQL + " AND   D.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
    End If
    If OptDc(2).Value = True Then
        SQL = SQL + " UNION ALL" + Chr(13)
    End If
    If OptDc(1).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " L.Registro       AS Registro ," + Chr(13)
        SQL = SQL + " L.Empresa        AS Empresa ," + Chr(13)
        SQL = SQL + " L.Data           AS Data ," + Chr(13)
        SQL = SQL + " L.Lote           AS Lote," + Chr(13)
        SQL = SQL + " L.Credite        AS Partida," + Chr(13)
        SQL = SQL + " C.Classificacao  AS ClassificacaoPartida," + Chr(13)
        SQL = SQL + " C.Descricao      AS DescricaoPartida," + Chr(13)
        SQL = SQL + " L.Debite         AS CPartida," + Chr(13)
        SQL = SQL + " D.Classificacao  AS ClassificacaoCPartida," + Chr(13)
        SQL = SQL + " D.Descricao      AS DescricaoCPartida," + Chr(13)
        SQL = SQL + " L.Historico      AS Historico," + Chr(13)
        SQL = SQL + " L.Valor          AS ValorPartida," + Chr(13)
        SQL = SQL + " -L.Valor         AS ValorCPartida," + Chr(13)
        SQL = SQL + " L.TipoMovimento  AS TipoMovimento," + Chr(13)
        SQL = SQL + " V.CCusto AS CCusto," + Chr(13)
        SQL = SQL + " W.Nome AS CCustoNome," + Chr(13)
        SQL = SQL + " CASE WHEN V.DC = 'D' THEN" + Chr(13)
        SQL = SQL + "      V.Valor" + Chr(13)
        SQL = SQL + " ELSE"
        SQL = SQL + "      0" + Chr(13)
        SQL = SQL + " END AS VrDebite," + Chr(13)
        SQL = SQL + " CASE WHEN V.DC = 'C' THEN" + Chr(13)
        SQL = SQL + "      V.Valor" + Chr(13)
        SQL = SQL + " ELSE" + Chr(13)
        SQL = SQL + "      0" + Chr(13)
        SQL = SQL + " END AS VrCredite" + Chr(13)
        SQL = SQL + " FROM ContLancamento L,ContLancamentoCCusto V,ContPlano D,ContPlano C,CadCCusto W" + Chr(13)
        SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   L.Empresa  = V.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Debite   = D.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa  = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Credite  = C.Redutor " + Chr(13)
        SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
        SQL = SQL + " AND   V.CCusto   = W.Codigo" + Chr(13)
        SQL = SQL + " AND  (L.Registro,L.Empresa) IN (SELECT Registro,Empresa FROM " + "T" + UsuarioCodigo + "_ContLancamentoRel)" + Chr(13)
        SQL = SQL + " AND   C.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContLancamentoCCRelReg ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Registro,Empresa,Partida) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContLancamentoCCRelRed ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Partida,Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX ContLancamentoCCRelCC  ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (CCusto,Partida,Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
        
        
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela Temporária C.Custos ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoCCRel" + Chr(13)
    SQL = SQL + " NOLOGGING  AS" + Chr(13)
    SQL = SQL + " SELECT Classificacao,Descricao,CCusto,CCNome,SUM(Valor) AS Total,Conta" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "(" + Chr(13)
    If OptDc(0).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " SUBSTR(D.Classificacao,1,6)||' '||DECODE(L.Debite,'00000-0','',D.Descricao)||' '||SUBSTR(D.Classificacao,7) AS Conta," + Chr(13)
        SQL = SQL + " D.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + " DECODE(L.Debite,'00000-0','',D.Descricao) AS Descricao ," + Chr(13)
        SQL = SQL + " V.CCusto  AS CCusto ," + Chr(13)
        SQL = SQL + " CC.Nome   AS CCNome ," + Chr(13)
        SQL = SQL + " DECODE(L.Debite,'00000-0',0,V.Valor) * -1 AS Valor" + Chr(13)
        SQL = SQL + " FROM  ContLancamento L,ContPlano D,ContLancamentoCCusto V,CadCCusto CC" + Chr(13)
        SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + " AND   V.CCusto  = CC.Codigo" + Chr(13)
        SQL = SQL + " AND   V.DC = 'D'" + Chr(13)
        SQL = SQL + " AND   L.Debite = D.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = D.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Registro BETWEEN " + MSqlStr(TxtRegistroMin) + " AND " + MSqlStr(TxtRegistroMax) + Chr(13)
        SQL = SQL + " AND   L.Data BETWEEN " + MsqlDat(TxtDataMin) + " AND " + MsqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   L.Lote BETWEEN " + MSqlStr(TxtLoteMin) + " AND " + MSqlStr(TxtLoteMax) + Chr(13)
        SQL = SQL + " AND   D.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
    End If
    If OptDc(2).Value = True Then
        SQL = SQL + " UNION ALL" + Chr(13)
    End If
    If OptDc(1).Value = True Or OptDc(2).Value = True Then
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " SUBSTR(C.Classificacao,1,6)||' '||DECODE(L.Credite,'00000-0','',C.Descricao)||' '||SUBSTR(C.Classificacao,7) AS Conta," + Chr(13)
        SQL = SQL + " C.Classificacao  AS Classificacao ," + Chr(13)
        SQL = SQL + " DECODE(L.Credite,'00000-0','',C.Descricao) AS Descricao ," + Chr(13)
        SQL = SQL + " V.CCusto  AS CCusto ," + Chr(13)
        SQL = SQL + " CC.Nome   AS CCNome ," + Chr(13)
        SQL = SQL + " DECODE(L.Credite,'00000-0',0,V.Valor) AS Valor" + Chr(13)
        SQL = SQL + " FROM  ContLancamento L,ContPlano C,ContLancamentoCCusto V,CadCCusto CC" + Chr(13)
        SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + " AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + " AND   V.CCusto  = CC.Codigo" + Chr(13)
        SQL = SQL + " AND   V.DC = 'C'" + Chr(13)
        SQL = SQL + " AND   L.Credite = C.Redutor" + Chr(13)
        SQL = SQL + " AND   L.Empresa = C.Empresa" + Chr(13)
        SQL = SQL + " AND   L.Registro BETWEEN " + MSqlStr(TxtRegistroMin) + " AND " + MSqlStr(TxtRegistroMax) + Chr(13)
        SQL = SQL + " AND   L.Data BETWEEN " + MsqlDat(TxtDataMin) + " AND " + MsqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   L.Lote BETWEEN " + MSqlStr(TxtLoteMin) + " AND " + MSqlStr(TxtLoteMax) + Chr(13)
        SQL = SQL + " AND   C.Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
    End If
    SQL = SQL + ")" + Chr(13)
    SQL = SQL + "GROUP BY Classificacao,Descricao,CCusto,CCNome,Conta"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Criando Indices ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Registro,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX CCusto ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (CCusto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Redutor,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classificacao ON " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Classificacao,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ChkTodas.Value = 1 Then
        '****************************************************************************************************************************
        Me.Caption = "Gerando Contas Não Movimentada ...": DoEvents
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContLancamentoCCRel (Classificacao,Descricao,CCusto,CcNome,Total,Conta) " + Chr(13)
        SQL = SQL + " SELECT Classificacao,Descricao,'00000','NÃO DEFINIDO','0',SUBSTR(Classificacao, 1, 6) || ' ' || SUBSTR(Descricao || '                              ',1,31) || SUBSTR(Classificacao, 7)" + Chr(13)
        SQL = SQL + " FROM ContPlano WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND  Classificacao IN (SELECT Classificacao FROM ContPlano" + Chr(13)
        SQL = SQL + "                        WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                        AND Elementar = 'E'" + Chr(13)
        SQL = SQL + "                        AND Classificacao BETWEEN " + MSqlStr(TxtContaMin) + " AND " + MSqlStr(TxtContaMax) + Chr(13)
        SQL = SQL + "                        MINUS" + Chr(13)
        SQL = SQL + "                        SELECT Classificacao FROM " + "T" + UsuarioCodigo + "_ContLancamentoCCRel " + Chr(13)
        SQL = SQL + "                       )"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatório ...": DoEvents
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption + Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
