VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivOpeRelCat44Rec 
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
   Icon            =   "FrmLivOpeRelCat44Rec.frx":0000
   LinkTopic       =   "Form1"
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
      Begin VB.CommandButton CmdImportar 
         Caption         =   "Importar do Superus"
         Height          =   1755
         Left            =   180
         Picture         =   "FrmLivOpeRelCat44Rec.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   1920
         Width           =   4320
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   150
         Picture         =   "FrmLivOpeRelCat44Rec.frx":0FBF
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4300
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   150
         Picture         =   "FrmLivOpeRelCat44Rec.frx":1549
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2650
         Picture         =   "FrmLivOpeRelCat44Rec.frx":1853
         Style           =   1  'Graphical
         TabIndex        =   18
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
         Height          =   1620
         Left            =   150
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4305
         _Version        =   65536
         _ExtentX        =   7594
         _ExtentY        =   2857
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
            Height          =   1050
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
         TabIndex        =   11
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
            Picture         =   "FrmLivOpeRelCat44Rec.frx":1B5D
            Style           =   1  'Graphical
            TabIndex        =   16
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6075
            Picture         =   "FrmLivOpeRelCat44Rec.frx":2427
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5750
            Picture         =   "FrmLivOpeRelCat44Rec.frx":2CF1
            Style           =   1  'Graphical
            TabIndex        =   14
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
            TabIndex        =   13
            Top             =   480
            Width           =   6690
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmLivOpeRelCat44Rec.frx":35BB
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivOpeRelCat44Rec.frx":3E85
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
            TabIndex        =   12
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
            TabIndex        =   19
            Top             =   5800
            Width           =   6700
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   1005
         Left            =   150
         TabIndex        =   3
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
            TabIndex        =   9
            Top             =   540
            Width           =   1200
         End
         Begin VB.TextBox TxtProMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3000
            MaxLength       =   7
            TabIndex        =   7
            Top             =   190
            Width           =   1200
         End
         Begin VB.TextBox TxtProMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1150
            MaxLength       =   7
            TabIndex        =   5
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
            TabIndex        =   8
            Top             =   660
            Width           =   1350
         End
         Begin VB.Label LblEmissaoPer 
            AutoSize        =   -1  'True
            Caption         =   "Produtos :"
            Height          =   210
            Left            =   150
            TabIndex        =   4
            Top             =   195
            Width           =   735
         End
         Begin VB.Label LblEmissaoA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2650
            TabIndex        =   6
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
         Picture         =   "FrmLivOpeRelCat44Rec.frx":474F
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "FrmLivOpeRelCat44Rec"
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
    TxtUltPagina = "1"
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    
    '******************************PADRONIZACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Departamento":  LstTam(LstMax) = 2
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
    Screen.MousePointer = 0
End Sub
Private Sub CmdImportar_Click()
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("A Data do Inventário Deverá ser " + Format(TblWorkEmp("Data"), "DD/MM/YYYY") + " ..." + Chr(13) + Chr(13) + "Gerar DADOS para a Tabela LivCat44 ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
    Me.Show: DoEvents
    If Msg = vbNo Then Exit Sub
    '************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************************
    SQL = " DELETE LivCat44" + Chr(13)
    SQL = SQL + " WHERE Data = " + MSqlDat(TblWorkEmp("Data"))
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_CAT44" + Link + Chr(13)
    SQL = SQL + " WHERE Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " AND   Estoque > 0"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Aliquota = TblCons("Aliquota")
            '********************************************************************************************************************
            If TipoEmpresa <> "M" Then
               If TblCons("Pvv") = 0 Then
                   VrlIcms = Int((TblCons("PrecoUnitario") * (TblCons("Iva") / 100) + TblCons("PrecoUnitario")) * TblCons("Estoque") * 100 + 0.5) / 100
               Else
                   VrlIcms = Int((TblCons("Pvv")) * TblCons("Estoque") * 100 + 0.5) / 100
               End If
               Imposto = Int(VrlIcms * Aliquota + 0.5) / 100
            Else
               If TblCons("Pvv") = 0 Then
                   VrlIcms = Int((TblCons("PrecoUnitario") * TblCons("Iva") / 100) * TblCons("Estoque") * 100 + 0.5) / 100
               Else
                   VrlIcms = Int((TblCons("Pvv")) * TblCons("Estoque") * 100 + 0.5) / 100
               End If
               Imposto = Int(VrlIcms * Aliquota + 0.5) / 100
            End If
            '********************************************************************************************************************
            SQL = " INSERT INTO LivCat44 (" + Chr(13)
            SQL = SQL + " Codigo ," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " Data," + Chr(13)
            SQL = SQL + " Estoque," + Chr(13)
            SQL = SQL + " Puue," + Chr(13)
            SQL = SQL + " PuueTotal," + Chr(13)
            SQL = SQL + " Pvv," + Chr(13)
            SQL = SQL + " Iva," + Chr(13)
            SQL = SQL + " Aliquota," + Chr(13)
            SQL = SQL + " ValorIcms)" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(PFormat(TblCons("Codigo"), "#####-#")) + "," + Chr(13)
            SQL = SQL + MSqlStr(PFormat(TblCons("NumeroLoja"), "##")) + "," + Chr(13)
            SQL = SQL + MSqlDat(TblCons("Data")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Estoque")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblCons("PrecoUnitario")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Estoque") * TblCons("PrecoUnitario")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Pvv")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Iva")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Aliquota")) + "," + Chr(13)
            SQL = SQL + MSqlNum(Imposto) + ")"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '************************************************************************************************************************
    Screen.MousePointer = 0
    '************************************************************************************************************************
End Sub
Private Sub FiltroSelecao()
    '****************************************************************************************************************************
    SQL = "SELECT Min(Codigo) AS Resultado FROM CadProduto "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtProMin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Codigo) AS Resultado FROM CadProduto "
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
Private Sub TxtProMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProMin.SelStart = 0
    TxtProMin.SelLength = Len(TxtProMin)
    TxtProMin.BackColor = &H80000016
End Sub
Private Sub TxtProMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProMin = ""
        FocoPoint = True
        Set Foco = Me.TxtProMin
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProMin_LostFocus()
    '****************************************************************************************************************************
    If TxtProMin <> "" Then
        MascTip = "#####-#": MascCpo = TxtProMin: Mascara: TxtProMin = MascRet
    End If
    '****************************************************************************************************************************
    TxtProMin.BackColor = &H80000005
    MensStatusBar ""
End Sub
'*********************************************************************************************************************************
Private Sub TxtProMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProMax.SelStart = 0
    TxtProMax.SelLength = Len(TxtProMax)
    TxtProMax.BackColor = &H80000016
End Sub
Private Sub TxtProMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProMax = ""
        FocoPoint = True
        Set Foco = Me.TxtProMax
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProMax_LostFocus()
    '****************************************************************************************************************************
    If TxtProMax <> "" Then
        MascTip = "#####-#": MascCpo = TxtProMax: Mascara: TxtProMax = MascRet
    End If
    '****************************************************************************************************************************
    TxtProMax.BackColor = &H80000005
    MensStatusBar ""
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
    CmdImpOK.Enabled = False
End Sub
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
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " D.Codigo AS Codigo," + Chr(13)
    SQL = SQL + " D.Descricao AS Nome" + Chr(13)
    SQL = SQL + " FROM CadProduto P,CadProdutoDepartamento D,LivCat44 L " + Chr(13)
    SQL = SQL + " WHERE P.Departamento = D.Codigo" + Chr(13)
    SQL = SQL + " AND P.Codigo = L.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
    SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " AND   L.Estoque > 0" + Chr(13)
    SQL = SQL + " GROUP BY D.Codigo,D.Descricao" + Chr(13)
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
     SQL = SQL + " Observacao    VARCHAR2(20)," + Chr(13)
     SQL = SQL + " Filtro        VARCHAR2(2048)," + Chr(13)
     SQL = SQL + " UltPagina     NUMBER(5)" + Chr(13)
     SQL = SQL + " )"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     '********************************************* WORKEMPOBS *******************************************************************
     '****************************************************************************************************************************
     SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
     SQL = SQL + " (Empresa,DataBase,Observacao,Filtro,UltPagina)" + Chr(13)
     SQL = SQL + " VALUES ("
     SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
     SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
     SQL = SQL + " " + MSqlStr(LstNom(A)) + "," + Chr(13)
     SQL = SQL + " " + MSqlStr(Left(PLstSel("T", Lista(A), LstTam(A), "R", True), 2048)) + "," + Chr(13)
     SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     Me.Caption = "Selecionando Arquivos...": DoEvents
     '****************************************************************************************************************************
     SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_CadProdutoRel"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_CadProdutoRel AS" + Chr(13)
     SQL = SQL + " SELECT  * FROM CadProduto" + Chr(13)
     SQL = SQL + " WHERE Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
     SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "Departamento") + Chr(13)
     SQL = SQL + " AND   Codigo IN(SELECT Codigo" + Chr(13)
     SQL = SQL + "                 FROM  LivCat44" + Chr(13)
     SQL = SQL + "                 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
     SQL = SQL + "                 AND   Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
     SQL = SQL + "                 AND   Estoque > 0" + Chr(13)
     SQL = SQL + "                 )" + Chr(13)
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     SQL = " CREATE INDEX IX_Codigo ON " + "T" + UsuarioCodigo + "_CadProdutoRel (Codigo) COMPUTE STATISTICS NOLOGGING"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     Me.Caption = "Limpando Tabelas": DoEvents
     '****************************************************************************************************************************
     SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivCat44Rel"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivCat44Rel AS" + Chr(13)
     SQL = SQL + " SELECT * FROM LivCat44" + Chr(13)
     SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
     SQL = SQL + " AND   Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
     SQL = SQL + " AND   Estoque > 0" + Chr(13)
     SQL = SQL + " AND   Codigo IN(SELECT Codigo FROM " + "T" + UsuarioCodigo + "_CadProdutoRel)"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     Me.Caption = "Criando Indices": DoEvents
     '****************************************************************************************************************************
     SQL = " CREATE INDEX IX_LivCat44Rel ON " + "T" + UsuarioCodigo + "_LivCat44Rel (Codigo) COMPUTE STATISTICS NOLOGGING"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     '************************************************************************************************************************
     Me.Caption = "Gerando Relatorio...": DoEvents
     '****************************************************************************************************************************
     If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
     Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
     Imprimir.WindowTitle = Me.Caption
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
 

