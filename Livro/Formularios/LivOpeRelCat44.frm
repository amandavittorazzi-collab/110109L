VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form LivOpeRelCat44 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação do Livro Fiscal CAT-44 28/03/2008"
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
   Icon            =   "LivOpeRelCat44.frx":0000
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
      Begin VB.Frame Frame2 
         Height          =   495
         Left            =   180
         TabIndex        =   8
         Top             =   2970
         Width           =   4300
         Begin VB.OptionButton OptSetor 
            Caption         =   "Cod.Fiscal"
            Height          =   225
            Index           =   2
            Left            =   2850
            TabIndex        =   11
            Top             =   180
            Width           =   1155
         End
         Begin VB.OptionButton OptSetor 
            Caption         =   "Departamento"
            Height          =   225
            Index           =   1
            Left            =   1320
            TabIndex        =   10
            Top             =   180
            Width           =   1635
         End
         Begin VB.OptionButton OptSetor 
            Caption         =   "Setor"
            Height          =   225
            Index           =   0
            Left            =   270
            TabIndex        =   9
            Top             =   180
            Value           =   -1  'True
            Width           =   1155
         End
      End
      Begin VB.Frame Frame1 
         Height          =   495
         Left            =   150
         TabIndex        =   3
         Top             =   2130
         Width           =   4300
         Begin VB.OptionButton OptTipo 
            Caption         =   "Tributados"
            Height          =   225
            Index           =   0
            Left            =   150
            TabIndex        =   4
            Top             =   180
            Width           =   1155
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Isentos"
            Height          =   225
            Index           =   1
            Left            =   1290
            TabIndex        =   5
            Top             =   180
            Width           =   975
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Outras"
            Height          =   225
            Index           =   2
            Left            =   2310
            TabIndex        =   6
            Top             =   180
            Width           =   885
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Geral"
            Height          =   225
            Index           =   3
            Left            =   3300
            TabIndex        =   7
            Top             =   180
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   150
         Picture         =   "LivOpeRelCat44.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4300
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   150
         Picture         =   "LivOpeRelCat44.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2650
         Picture         =   "LivOpeRelCat44.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   27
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
         TabIndex        =   20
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
            Picture         =   "LivOpeRelCat44.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   25
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6075
            Picture         =   "LivOpeRelCat44.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   24
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5750
            Picture         =   "LivOpeRelCat44.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   23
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
            TabIndex        =   22
            Top             =   480
            Width           =   6690
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "LivOpeRelCat44.frx":2906
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "LivOpeRelCat44.frx":31D0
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
            TabIndex        =   21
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
            TabIndex        =   28
            Top             =   5800
            Width           =   6700
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   1005
         Left            =   150
         TabIndex        =   12
         Top             =   3780
         Width           =   4305
         _Version        =   65536
         _ExtentX        =   7585
         _ExtentY        =   1773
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
         Begin VB.TextBox TxtUltPagina 
            Alignment       =   1  'Right Justify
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
            Left            =   3000
            MaxLength       =   10
            TabIndex        =   18
            Top             =   540
            Width           =   1200
         End
         Begin VB.TextBox TxtProMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3000
            MaxLength       =   7
            TabIndex        =   16
            Top             =   190
            Width           =   1200
         End
         Begin VB.TextBox TxtProMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1150
            MaxLength       =   7
            TabIndex        =   14
            Top             =   190
            Width           =   1200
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
            TabIndex        =   17
            Top             =   660
            Width           =   1350
         End
         Begin VB.Label LblEmissaoPer 
            AutoSize        =   -1  'True
            Caption         =   "Produtos :"
            Height          =   210
            Left            =   150
            TabIndex        =   13
            Top             =   195
            Width           =   735
         End
         Begin VB.Label LblEmissaoA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2650
            TabIndex        =   15
            Top             =   190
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
         Picture         =   "LivOpeRelCat44.frx":3A9A
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "LivOpeRelCat44"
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
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Setor":  LstTam(LstMax) = 2
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    FiltroSelecao
    '****************************************************************************************************************************
    TxtProMin.SetFocus
    '****************************************************************************************************************************
    Padrao_CodigoFiscal
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub FiltroSelecao()
    '****************************************************************************************************************************
    SQL = "SELECT Min(Codigo) as Resultado FROM CadProduto "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtProMin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Codigo) as Resultado FROM CadProduto "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtProMax = TblCons(0)
    Set TblCons = Nothing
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
            NOME = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(NOME) + Space(40), 40) + UCase(Rpt))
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
Private Sub OptTipo_Click(Index As Integer)
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub OptSetor_Click(Index As Integer)
    If Index = 0 Then LstNom(1) = "Setor":   LstTam(1) = 2
    If Index = 1 Then LstNom(2) = "Departamento":   LstTam(1) = 2
    If Index = 2 Then LstNom(3) = "Cod.Fiscal":   LstTam(1) = 2
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    LblLista(1) = UCase(LstNom(Index + 1))
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub TxtProMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProMin.SelStart = 0
    TxtProMin.SelLength = Len(TxtProMin.Text)
    TxtProMin.BackColor = &H80000016
End Sub
Private Sub TxtProMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProMin.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtProMin
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProMin_LostFocus()
    '****************************************************************************************************************************
    If TxtProMin.Text <> "" Then
        MascTip = "#####-#": MascCpo = TxtProMin.Text: Mascara: TxtProMin.Text = MascRet
    End If
    '****************************************************************************************************************************
    TxtProMin.BackColor = &H80000005
    MensStatusBar ""
End Sub
'*********************************************************************************************************************************
Private Sub TxtProMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProMax.SelStart = 0
    TxtProMax.SelLength = Len(TxtProMax.Text)
    TxtProMax.BackColor = &H80000016
End Sub
Private Sub TxtProMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProMax.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtProMax
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProMax_LostFocus()
    '****************************************************************************************************************************
    If TxtProMax.Text <> "" Then
        MascTip = "#####-#": MascCpo = TxtProMax.Text: Mascara: TxtProMax.Text = MascRet
    End If
    '****************************************************************************************************************************
    TxtProMax.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtUltPagina_GotFocus()
    TxtUltPagina.SelStart = 0
    TxtUltPagina.SelLength = Len(TxtUltPagina.Text)
End Sub
'*********************************************************************************************************************************
Private Sub TxtUltPagina_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUltPagina_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
            MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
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
    If OptSetor(0) Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento D,CadProdutoSetor V" + Chr(13)
        SQL = SQL + " WHERE P.Setor = V.Codigo" + Chr(13)
        SQL = SQL + " AND   CASE WHEN DEPARTAMENTOANTATE > " + MSqlDat(TblWorkEmp("Data")) + " THEN" + Chr(13)
        SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
        SQL = SQL + "       ELSE" + Chr(13)
        SQL = SQL + "            DEPARTAMENTO" + Chr(13)
        SQL = SQL + "       END" + Chr(13)
        SQL = SQL + "       = D.Codigo" + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
        SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
        SQL = SQL + " AND P.Setor = V.Codigo" + Chr(13)
        SQL = SQL + " GROUP BY V.Codigo,V.Nome"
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
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    If OptSetor(1) Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento V" + Chr(13)
        SQL = SQL + " WHERE CASE WHEN DEPARTAMENTOANTATE >  " + MSqlDat(TblWorkEmp("Data")) + " THEN" + Chr(13)
        SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
        SQL = SQL + "       ELSE" + Chr(13)
        SQL = SQL + "            DEPARTAMENTO" + Chr(13)
        SQL = SQL + "       END" + Chr(13)
        SQL = SQL + "       = V.Codigo" + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
        SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
        SQL = SQL + " AND P.Setor = V.Codigo" + Chr(13)
        SQL = SQL + " GROUP BY V.Codigo,V.Descricao"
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
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    If OptSetor(2) Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento D,CadProdutoCF V" + Chr(13)
        SQL = SQL + " WHERE NVL(P.CF,'00') = V.Codigo" + Chr(13)
        SQL = SQL + " AND   CASE WHEN DEPARTAMENTOANTATE >  " + MSqlDat(TblWorkEmp("Data")) + " THEN" + Chr(13)
        SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
        SQL = SQL + "       ELSE" + Chr(13)
        SQL = SQL + "            DEPARTAMENTO" + Chr(13)
        SQL = SQL + "       END" + Chr(13)
        SQL = SQL + "       = D.Codigo" + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
        SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
        SQL = SQL + " AND P.Setor = V.Codigo" + Chr(13)
        SQL = SQL + " GROUP BY V.Codigo,V.Nome"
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
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção"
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
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim ChaveFis(4) As String
    '****************************************************************************************************************************
    SQL = " SELECT Cep.UF as UF " + Chr(13)
    SQL = SQL + " FROM  CadEmpresa,Cep" + Chr(13)
    SQL = SQL + " WHERE CadEmpresa.Cep = Cep.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ChaveFis(1) = "-" + TblCons("UF") + "-1101"
    ChaveFis(2) = "-" + TblCons("UF") + "-1102"
    ChaveFis(3) = "-" + TblCons("UF") + "-1403"
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " DataBase      DATE        ," + Chr(13)
    SQL = SQL + " Observacao    VARCHAR2(20)," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)," + Chr(13)
    SQL = SQL + " UltPagina     NUMBER(5)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    '*********************************************** WorkEmpObs *************************************************************
    '************************************************************************************************************************
    For A = 1 To LstMax
        SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
        SQL = SQL + " (Empresa,DataBase,Observacao,Filtro,UltPagina)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(LstNom(A)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Left(Replace(PSqlSelLista(Lista(A), LstTam(A), "R", True), "'", ""), 2048)) + "," + Chr(13)
        SQL = SQL + AspTip + CStr(Val(TxtUltPagina) - 1) + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadProdutoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CadProdutoRel AS" + Chr(13)
    If OptSetor(0) Then
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " P.*" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento D,CadProdutoSetor V" + Chr(13)
        SQL = SQL + " WHERE P.Setor = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
        SQL = SQL + " AND   CASE WHEN DEPARTAMENTOANTATE >" + MSqlDat(TblWorkEmp("Data")) + " THEN" + Chr(13)
        SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
        SQL = SQL + "       ELSE" + Chr(13)
        SQL = SQL + "            DEPARTAMENTO" + Chr(13)
        SQL = SQL + "       END" + Chr(13)
        SQL = SQL + "       = D.Codigo" + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
        SQL = SQL + " AND P.Setor = V.Codigo" + Chr(13)
        SQL = SQL + PSqlSelLst("AND", "P.Setor", Lista(1), LstTam(1), "R", True, , , True)
    End If
    '****************************************************************************************************************************
    If OptSetor(1) Then
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " P.*" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento V" + Chr(13)
        SQL = SQL + " WHERE P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
        SQL = SQL + " AND   CASE WHEN DEPARTAMENTOANTATE >  " + MSqlDat(TblWorkEmp("Data")) + " THEN" + Chr(13)
        SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
        SQL = SQL + "       ELSE" + Chr(13)
        SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
        SQL = SQL + "       END" + Chr(13)
        SQL = SQL + "       = V.Codigo" + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
        SQL = SQL + " AND P.Setor = V.Codigo" + Chr(13)
        SQL = SQL + " AND   CASE WHEN DEPARTAMENTOANTATE >  " + MSqlDat(TblWorkEmp("Data")) + " THEN" + Chr(13)
        SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
        SQL = SQL + "       ELSE" + Chr(13)
        SQL = SQL + "            DEPARTAMENTO" + Chr(13)
        SQL = SQL + "       END" + Chr(13)
        SQL = SQL + "       IN (" + PLstSel(Lista(1), LstTam(1), "R", True, True) + ")"
    End If
    '****************************************************************************************************************************
    If OptSetor(2) Then
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " P.*" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento V" + Chr(13)
        SQL = SQL + " WHERE P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
        SQL = SQL + " AND   CASE WHEN DEPARTAMENTOANTATE >  " + MSqlDat(TblWorkEmp("Data")) + " THEN" + Chr(13)
        SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
        SQL = SQL + "       ELSE" + Chr(13)
        SQL = SQL + "            DEPARTAMENTO" + Chr(13)
        SQL = SQL + "       END" + Chr(13)
        SQL = SQL + "       = V.Codigo" + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
        SQL = SQL + " AND P.Setor = V.Codigo" + Chr(13)
        SQL = SQL + " AND   CASE WHEN DEPARTAMENTOANTATE >  " + MSqlDat(TblWorkEmp("Data")) + " THEN" + Chr(13)
        SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
        SQL = SQL + "       ELSE" + Chr(13)
        SQL = SQL + "            DEPARTAMENTO" + Chr(13)
        SQL = SQL + "       END" + Chr(13)
        SQL = SQL + "       IN " + PLstSel(Lista(1), LstTam(1), "R", True, True)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Codigo ON " + UsuarioOracle + ".CadProdutoRel (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount("SELECT Codigo FROM CadProdutoRel")
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".LivEstoqueRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".LivEstoqueRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Codigo                  VARCHAR2(7)  ," + Chr(13)
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    
    SQL = SQL + " Estoque                 NUMBER(12,3) DEFAULT " + AspTip + "0" + AspTip + "," + Chr(13)
    SQL = SQL + " PUUE                    NUMBER(16,4) DEFAULT " + AspTip + "0" + AspTip + "," + Chr(13)
    SQL = SQL + " PUUETotal               NUMBER(16,4) DEFAULT " + AspTip + "0" + AspTip + "," + Chr(13)
    
    SQL = SQL + " PVV                     NUMBER(16,4) DEFAULT " + AspTip + "0" + AspTip + "," + Chr(13)
    SQL = SQL + " IVA                     NUMBER(12,3) DEFAULT " + AspTip + "0" + AspTip + "," + Chr(13)
    SQL = SQL + " ValorIcms               NUMBER(16,4) DEFAULT " + AspTip + "0" + AspTip + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " CREATE INDEX IX_LivEstoqueRel ON " + UsuarioOracle + ".LivEstoqueRel (Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    SQL = " INSERT INTO " + UsuarioOracle + ".LivEstoqueRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " Codigo ," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0," + Chr(13)
    SQL = SQL + "0 " + Chr(13)
    SQL = SQL + " FROM CadProdutoRel" + Chr(13)
    
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    GoTo 1000
    
    SQL = "SELECT Codigo,Nome FROM CadProdutoRel "
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            Termometro.Value = Termometro.Value + 1
            DoEvents
            '********************************************************************************************************************
            Produto = TblCons("Codigo")
            NOME = TblCons("Nome")
            '********************************************************************************************************************
            Me.Caption = "Carregando Produto : " + Produto + "   " + NOME
            '********************************************************************************************************************
            SQL = " SELECT CadProduto.CreditoPisPer AS CreditoPisPer,CadProduto.CreditoCofinsPer AS CreditoCofinsPer,CadProduto.Decreto,CadProduto.Situacao AS Situacao,LivSTributaria.Tipo AS Tipo" + Chr(13)
            SQL = SQL + " FROM  CadProduto,LivSTributaria" + Chr(13)
            SQL = SQL + " WHERE CadProduto.Situacao = LivSTributaria.Codigo " + Chr(13)
            SQL = SQL + " AND   CadProduto.Codigo = " + MSqlStr(Produto)
            Set TblConsPro = AbreTabela.SqlSELECT(SQL)
            CreditoPisPer = TblConsPro("CreditoPisPer")
            CreditoCofinsPer = TblConsPro("CreditoCofinsPer")
            Decreto = TblConsPro("Decreto")
            Tipo = TblConsPro("Tipo")
            Set TblConsPro = Nothing
            '********************************************************************************************************************
            SQL = " SELECT IcmsAliquota" + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " LivDepartamento" + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            If Tipo <> "ST" Then
               SQL = SQL + " Chave IN (" + MSqlStr(Decreto + ChaveFis(1)) + "," + MSqlStr(Decreto + ChaveFis(2)) + ")" + Chr(13)
            Else
               SQL = SQL + " Chave IN (" + MSqlStr(Decreto + ChaveFis(3)) + "," + MSqlStr(Decreto + ChaveFis(4)) + ")" + Chr(13)
            End If
            Set TblConsAliq = AbreTabela.SqlSELECT(SQL)
            If TblConsAliq.EOF Then
               AliquotaIcms = 0
            Else
               AliquotaIcms = TblConsAliq("IcmsAliquota")
            End If
            Set TblConsAliq = Nothing
            '****************************************************************************************************************************
            EstoqueEmpresa = TblWorkEmp("Empresa")
            EstoqueData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
            EstoqueProduto = Produto
            '****************************************************************************************************************************
            EstoqueEmpresa = EstoqueEmpresa
            EstoqueProduto = Produto
            '************************************************************************************************************************
            Call VerEstoque("LivEstMovimento", EstoqueEmpresa, EstoqueProduto, EstoqueData, "Final")
            '************************************************************************************************************************
            QuantidadeFim = EstoqueFimQtd
            CustoMedioFim = EstoqueFimUni
            CustoMedioFimTotal = EstoqueFimVlr
            '************************************************************************************************************************
            CustoBaseTotal = CustoMedioFimTotal / (1 - ((CreditoPisPer + CreditoCofinsPer + AliquotaIcms) / 100))
            ValorPis = CustoBaseTotal * CreditoPisPer / 100
            ValorCofins = CustoBaseTotal * CreditoCofinsPer / 100
            ValorIcms = CustoBaseTotal * AliquotaIcms / 100
            '************************************************************************************************************************
            SQL = "UPDATE " + UsuarioOracle + ".LivEstoqueRel SET " + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + " QuantidadeFim = " + AspTip + MStr(EstoqueFimQtd) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioFim = " + AspTip + MStr(EstoqueFimUni) + AspTip + "," + Chr(13)
            SQL = SQL + " CustoMedioFimTotal = " + AspTip + MStr(EstoqueFimVlr) + AspTip + "," + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + " ValorPis = " + AspTip + MStr(ValorPis) + AspTip + "," + Chr(13)
            SQL = SQL + " ValorCofins = " + AspTip + MStr(ValorCofins) + AspTip + "," + Chr(13)
            SQL = SQL + " ValorIcms = " + AspTip + MStr(ValorIcms) + AspTip + " " + Chr(13)
            '************************************************************************************************************************
            SQL = SQL + " WHERE  "
            SQL = SQL + " Codigo = " + AspTip + Produto + AspTip
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldos ..."
    '****************************************************************************************************************************
    SQL = " DELETE  " + UsuarioOracle + ".LivEstoqueRel WHERE QuantidadeFim <= " + AspTip + "0" + AspTip + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
1000
    
    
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
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
 

