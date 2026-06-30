VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivOpeRelCat44 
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
   Icon            =   "FrmLivOpeRelCat44.frx":0000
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
      Begin Threed.SSFrame SSFrame1 
         Height          =   795
         Left            =   150
         TabIndex        =   26
         Top             =   1830
         Width           =   4305
         _Version        =   65536
         _ExtentX        =   7594
         _ExtentY        =   1402
         _StockProps     =   14
         Caption         =   "SITUAÇÃO APÓS A DATA ANALISADA"
         ForeColor       =   4194368
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin VB.OptionButton OptTipo 
            Caption         =   "Geral"
            Height          =   225
            Index           =   3
            Left            =   3300
            TabIndex        =   30
            Top             =   360
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Outras"
            Height          =   225
            Index           =   2
            Left            =   2310
            TabIndex        =   29
            Top             =   360
            Width           =   885
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Isentos"
            Height          =   225
            Index           =   1
            Left            =   1290
            TabIndex        =   28
            Top             =   360
            Width           =   975
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Tributados"
            Height          =   225
            Index           =   0
            Left            =   150
            TabIndex        =   27
            Top             =   360
            Width           =   1155
         End
      End
      Begin VB.CheckBox ChkExistente 
         Caption         =   "UTILIZAR DADOS JÁ EXISTÊNTES"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   150
         TabIndex        =   25
         Top             =   3480
         Width           =   4305
      End
      Begin VB.CheckBox ChkArquivar 
         Caption         =   "ARQUIVAR PARA GERAR O ARQUIVO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   375
         Left            =   150
         TabIndex        =   24
         Top             =   3090
         Width           =   4305
      End
      Begin VB.Frame Frame2 
         Height          =   495
         Left            =   150
         TabIndex        =   3
         Top             =   2610
         Width           =   4305
         Begin VB.OptionButton OptSetor 
            Caption         =   "Cod.Fiscal"
            Height          =   225
            Index           =   2
            Left            =   2850
            TabIndex        =   6
            Top             =   180
            Width           =   1155
         End
         Begin VB.OptionButton OptSetor 
            Caption         =   "Departamento"
            Height          =   225
            Index           =   1
            Left            =   1320
            TabIndex        =   5
            Top             =   180
            Width           =   1635
         End
         Begin VB.OptionButton OptSetor 
            Caption         =   "Setor"
            Height          =   225
            Index           =   0
            Left            =   300
            TabIndex        =   4
            Top             =   180
            Value           =   -1  'True
            Width           =   1155
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   150
         Picture         =   "FrmLivOpeRelCat44.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4300
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   150
         Picture         =   "FrmLivOpeRelCat44.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2650
         Picture         =   "FrmLivOpeRelCat44.frx":0B9E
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
            Picture         =   "FrmLivOpeRelCat44.frx":0EA8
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
            Picture         =   "FrmLivOpeRelCat44.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5750
            Picture         =   "FrmLivOpeRelCat44.frx":203C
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
            Picture         =   "FrmLivOpeRelCat44.frx":2906
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmLivOpeRelCat44.frx":31D0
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
      Begin Threed.SSFrame FraData 
         Height          =   1005
         Left            =   150
         TabIndex        =   7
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
            TabIndex        =   13
            Top             =   540
            Width           =   1200
         End
         Begin VB.TextBox TxtProMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3000
            MaxLength       =   7
            TabIndex        =   11
            Top             =   190
            Width           =   1200
         End
         Begin VB.TextBox TxtProMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1150
            MaxLength       =   7
            TabIndex        =   9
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
            TabIndex        =   12
            Top             =   660
            Width           =   1350
         End
         Begin VB.Label LblEmissaoPer 
            AutoSize        =   -1  'True
            Caption         =   "Produtos :"
            Height          =   210
            Left            =   150
            TabIndex        =   8
            Top             =   195
            Width           =   735
         End
         Begin VB.Label LblEmissaoA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2650
            TabIndex        =   10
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
         Picture         =   "FrmLivOpeRelCat44.frx":3A9A
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "FrmLivOpeRelCat44"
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
    Screen.MousePointer = 0
End Sub
Private Sub ChkArquivar_Click()
    If ChkArquivar.Value = 1 Then
        ChkExistente.Value = 0
    End If
End Sub
Private Sub ChkExistente_Click()
    If ChkExistente.Value = 1 Then
        ChkArquivar.Value = 0
        ChkArquivar.Visible = False
    Else
        ChkArquivar.Visible = True
    End If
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
Private Sub OptTipo_Click(Index As Integer)
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub OptSetor_Click(Index As Integer)
    If Index = 0 Then LstNom(1) = "Setor":   LstTam(1) = 2
    If Index = 1 Then LstNom(2) = "Departamento":   LstTam(1) = 2
    If Index = 2 Then LstNom(3) = "Cod.Fiscal":   LstTam(1) = 3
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
    GerarDepartamento
    CarregaLista (1)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub GerarDepartamento()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Analisando Departamentos Anterior ...": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_CadProdutoDeptoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_CadProdutoDeptoRel AS" + Chr(13)
    SQL = SQL + " SELECT P.Produto AS Produto, P.Codigo AS Anterior,P.Codigo AS Atual FROM CadProdutoDeptoHis P" + Chr(13)
    SQL = SQL + " WHERE (P.Produto,P.Inicio) IN (" + Chr(13)
    SQL = SQL + "                                SELECT Produto, MAX(Inicio) FROM CadProdutoDeptoHis" + Chr(13)
    SQL = SQL + "                                WHERE Produto BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
    SQL = SQL + "                                AND   Inicio <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + "                                GROUP BY Produto" + Chr(13)
    SQL = SQL + "                               )" + Chr(13)
    SQL = SQL + " AND   Produto BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivEstInvDepAntRel_AN ON " + "T" + UsuarioCodigo + "_LivEstInvDepAntRel (Anterior,Produto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivEstInvDepAntRel_PR ON " + "T" + UsuarioCodigo + "_LivEstInvDepAntRel (Produto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*********************************************************************************************************************************
    Me.Caption = "Analisando Departamentos Atual ...": DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE  " + "T" + UsuarioCodigo + "_CadProdutoDeptoRel  C  SET" + Chr(13)
    SQL = SQL + " C.Atual = ( SELECT P.Codigo" + Chr(13)
    SQL = SQL + "            FROM CadProdutoDeptoHis P" + Chr(13)
    SQL = SQL + "            WHERE (P.Produto,P.Inicio) IN (" + Chr(13)
    SQL = SQL + "                                            SELECT Produto, MAX(Inicio) FROM CadProdutoDeptoHis" + Chr(13)
    SQL = SQL + "                                            WHERE Produto BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
    SQL = SQL + "                                            AND   Inicio <= " + MSqlDat(CDate(TblWorkEmp("Data") + 1)) + Chr(13)
    SQL = SQL + "                                            GROUP BY Produto" + Chr(13)
    SQL = SQL + "                                           )" + Chr(13)
    SQL = SQL + "             AND   P.Produto = C.Produto" + Chr(13)
    SQL = SQL + "           )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_LivEstInvDepAntRel_AT ON " + "T" + UsuarioCodigo + "_LivEstInvDepAntRel (Atual,Produto) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*********************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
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
    If OptSetor(0) Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento D,CadProdutoSetor V," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
        SQL = SQL + " WHERE P.Setor = V.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Codigo = Z.Produto" + Chr(13)
        SQL = SQL + " AND   Z.Atual= D.Codigo" + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
        SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    If OptSetor(1) Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento V," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
        SQL = SQL + " WHERE P.Codigo = Z.Produto" + Chr(13)
        SQL = SQL + " AND   Z.Atual= V.Codigo" + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
        SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    If OptSetor(2) Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento D,CadProdutoCF V," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
        SQL = SQL + " WHERE P.Codigo = Z.Produto" + Chr(13)
        SQL = SQL + " AND   Z.Atual= D.Codigo" + Chr(13)
        SQL = SQL + " AND NVL(P.CF,'000') = V.Codigo" + Chr(13)
        If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
        If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
        If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
        SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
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
     If ChkArquivar.Value = 1 Then
         Me.Hide
         Msg = MsgBox("OS DADOS DESTE RELATÓRIO É QUE SERÁ INFORMADO AO FISCO ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
         Me.Show: DoEvents
         If Msg = vbNo Then
             ChkArquivar.Value = 0
         End If
     End If
     '****************************************************************************************************************************
     Screen.MousePointer = vbHourglass
     '****************************************************************************************************************************
     Dim ChaveFis(4) As String
     '****************************************************************************************************************************
     SQL = " SELECT Cep.UF AS UF " + Chr(13)
     SQL = SQL + " FROM  CadEmpresa,Cep" + Chr(13)
     SQL = SQL + " WHERE CadEmpresa.Cep = Cep.Codigo" + Chr(13)
     SQL = SQL + " AND   CadEmpresa.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
     Set TblCons = AbreTabela.SqlSELECT(SQL)
     ChaveFis(1) = "-" + TblCons("UF") + "-1101"
     ChaveFis(2) = "-" + TblCons("UF") + "-1102"
     ChaveFis(3) = "-" + TblCons("UF") + "-1403"
     Set TblCons = Nothing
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
     For A = 1 To LstMax
         SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_WorkEmpObs" + Chr(13)
         SQL = SQL + " (Empresa,DataBase,Observacao,Filtro,UltPagina)" + Chr(13)
         SQL = SQL + " VALUES ("
         SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
         SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
         SQL = SQL + " " + MSqlStr(LstNom(A)) + "," + Chr(13)
         SQL = SQL + " " + MSqlStr(Left(PLstSel("T", Lista(A), LstTam(A), "R", True), 2048)) + "," + Chr(13)
         SQL = SQL + MSqlStr(Val(TxtUltPagina) - 1) + ")"
         AbreTabela.SqlSELECT (SQL)
     Next A
     '****************************************************************************************************************************
     Me.Caption = "Selecionando Arquivos...": DoEvents
     '****************************************************************************************************************************
     SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_CadProdutoRel"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_CadProdutoRel AS" + Chr(13)
     If OptSetor(0) Then
         SQL = SQL + " SELECT " + Chr(13)
         SQL = SQL + " P.*" + Chr(13)
         SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento D,CadProdutoSetor V," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
         SQL = SQL + " WHERE P.Codigo = Z.Produto" + Chr(13)
         SQL = SQL + " AND   Z.Atual = D.Codigo" + Chr(13)
         SQL = SQL + " AND   P.Setor = V.Codigo" + Chr(13)
         SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
         If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
         If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
         If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
         SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Setor") + Chr(13)
     End If
     '****************************************************************************************************************************
     If OptSetor(1) Then
         SQL = SQL + " SELECT " + Chr(13)
         SQL = SQL + " P.*" + Chr(13)
         SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento V," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
         SQL = SQL + " WHERE P.Codigo = Z.Produto" + Chr(13)
         SQL = SQL + " AND   Z.Atual =  V.Codigo" + Chr(13)
         SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
         If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
         If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
         If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
         SQL = SQL + " AND   CASE WHEN DEPARTAMENTOANTATE < " + MSqlDat(CDate(TblWorkEmp("Data") + 1)) + " THEN" + Chr(13)
         SQL = SQL + "            DEPARTAMENTO" + Chr(13)
         SQL = SQL + "       ELSE" + Chr(13)
         SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
         SQL = SQL + "       END" + Chr(13)
         SQL = SQL + "       IN (" + PLstSel("T", Lista(1), LstTam(1), "R", True) + ")"
     End If
     '****************************************************************************************************************************
     If OptSetor(2) Then
         SQL = SQL + " SELECT " + Chr(13)
         SQL = SQL + " P.*" + Chr(13)
         SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento V," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
         SQL = SQL + " WHERE P.Codigo = Z.Produto" + Chr(13)
         SQL = SQL + " AND   Z.Atual =  V.Codigo" + Chr(13)
         SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
         If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
         If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
         If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
         SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.CF") + Chr(13)
     End If
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     SQL = " CREATE INDEX IX_Codigo ON " + "T" + UsuarioCodigo + "_CadProdutoRel (Codigo) COMPUTE STATISTICS NOLOGGING"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     Me.Caption = "Limpando Tabelas": DoEvents
     '****************************************************************************************************************************
     SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivEstoqueRel"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEstoqueRel" + Chr(13)
     SQL = SQL + " ("
     SQL = SQL + " Codigo                  VARCHAR2(7)  ," + Chr(13)
     SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
     SQL = SQL + " Estoque                 NUMBER(12,3) DEFAULT " + MSqlNum("0") + "," + Chr(13)
     SQL = SQL + " PUUE                    NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
     SQL = SQL + " PUUETotal               NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
     SQL = SQL + " PVV                     NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
     SQL = SQL + " IVA                     NUMBER(12,3) DEFAULT " + MSqlNum("0") + "," + Chr(13)
     SQL = SQL + " ValorIcms               NUMBER(16,4) DEFAULT " + MSqlNum("0") + ")" + Chr(13)
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     Me.Caption = "Criando Indices": DoEvents
     '****************************************************************************************************************************
     SQL = " CREATE INDEX IX_LivEstoqueRel ON " + "T" + UsuarioCodigo + "_LivEstoqueRel (Codigo) COMPUTE STATISTICS NOLOGGING"
     AbreTabela.SqlSELECT (SQL)
     '****************************************************************************************************************************
     If ChkExistente.Value = 0 Then
         Me.Caption = "Inserindo Quantidade": DoEvents
         '************************************************************************************************************************
         'QUANTIDADE
         '************************************************************************************************************************
         SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivEstoqueRel" + Chr(13)
         SQL = SQL + " NOLOGGING"
         SQL = SQL + " SELECT " + Chr(13)
         SQL = SQL + "  /*+ APPEND */ " + Chr(13)
         SQL = SQL + " L.Produto,L.Empresa,L.Final,0,0,0,0,0" + Chr(13)
         SQL = SQL + " FROM  LivEstMovimento L,CadProdutoRel P" + Chr(13)
         SQL = SQL + " WHERE L.Produto = P.Codigo" + Chr(13)
         SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + " AND   (L.Produto,L.Data) IN (SELECT Produto, Max(Data)" + Chr(13)
         SQL = SQL + "                              FROM  LivEstMovimento" + Chr(13)
         SQL = SQL + "                              WHERE Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         SQL = SQL + "                              AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + "                              AND   Final > 0" + Chr(13)
         SQL = SQL + "                              GROUP BY Produto" + Chr(13)
         SQL = SQL + "                             )" + Chr(13)
         SQL = SQL + " AND   L.Final > 0"
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "PVV/IVA": DoEvents
         '************************************************************************************************************************
         'UNITARIO
         '************************************************************************************************************************
         Arquivo.BeginTrans
         '************************************************************************************************************************
         SQL = " SELECT Codigo AS Produto,Pvv,Iva" + Chr(13)
         SQL = SQL + " FROM  CadProdutoPvv" + Chr(13)
         SQL = SQL + " WHERE (Codigo,Data) IN (SELECT Codigo, MAX(Data)" + Chr(13)
         SQL = SQL + "                         FROM  CadProdutoPvv" + Chr(13)
         SQL = SQL + "                         WHERE Data > " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         SQL = SQL + "                         GROUP BY Codigo" + Chr(13)
         SQL = SQL + "                         )" + Chr(13)
         SQL = SQL + " AND   Codigo IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel)" + Chr(13)
         SQL = SQL + " ORDER BY Codigo"
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         If Not (TblCons.EOF) Then
             TblCons.MoveFirst
             While Not (TblCons.EOF)
                '****************************************************************************************************************
                Produto = TblCons("Produto")
                '****************************************************************************************************************
                Me.Caption = "PVV/IVA Produto : " + Produto: DoEvents
                '****************************************************************************************************************
                SQL = " SELECT Iva" + Chr(13)
                SQL = SQL + " FROM  CadProdutoPvv" + Chr(13)
                SQL = SQL + " WHERE (Codigo,Data) IN (SELECT Codigo, MAX(Data)" + Chr(13)
                SQL = SQL + "                         FROM  CadProdutoPvv" + Chr(13)
                SQL = SQL + "                         WHERE Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
                SQL = SQL + "                         AND   Codigo = " + MSqlStr(TblCons("Produto")) + Chr(13)
                SQL = SQL + "                         GROUP BY Codigo" + Chr(13)
                SQL = SQL + "                         )" + Chr(13)
                Set TblConsIvaAnt = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsIvaAnt.EOF) Then
                   IvaAnt = TblConsIvaAnt("Iva")
                Else
                   IvaAnt = 0
                End If
                Set TblConsIvaAnt = Nothing
                '****************************************************************************************************************
                BaseIva = TblCons("IVA") - IvaAnt
                If BaseIva < 0 Then BaseIva = 0
                '****************************************************************************************************************
                SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEstoqueRel SET " + Chr(13)
                SQL = SQL + " PVV = " + MSqlNum(TblCons("PVV")) + "," + Chr(13)
                SQL = SQL + " IVA = " + MSqlNum(BaseIva) + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = " UPDATE LivCat44 SET " + Chr(13)
                SQL = SQL + " IVA = " + MSqlNum(BaseIva) + Chr(13)
                SQL = SQL + " WHERE Data  = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
                SQL = SQL + " AND   Codigo = " + MSqlStr(TblCons("Produto"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                TblCons.MoveNext
             Wend
         End If
         Set TblCons = Nothing
         '************************************************************************************************************************
         Arquivo.CommitTrans
         '************************************************************************************************************************
         Me.Caption = "Ultima Compra Fiscal": DoEvents
         '************************************************************************************************************************
         'UNITARIO
         '************************************************************************************************************************
         Arquivo.BeginTrans
         '************************************************************************************************************************
         SQL = " SELECT L.Produto AS Produto,(L.CustoTotal + Icms + PisCofins) / Quantidade AS Unitario" + Chr(13)
         SQL = SQL + "  FROM  LivEstMovimento L,CadProdutoRel P" + Chr(13)
         SQL = SQL + "  WHERE L.Produto = P.Codigo" + Chr(13)
         SQL = SQL + "  AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + "  AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "  AND   (L.Produto,L.Data) IN (SELECT Produto, MAX(Data)" + Chr(13)
         SQL = SQL + "                               FROM  LivEstMovimento" + Chr(13)
         SQL = SQL + "                               WHERE Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         SQL = SQL + "                               AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + "                               AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "                               GROUP BY Produto" + Chr(13)
         SQL = SQL + "                              )               " + Chr(13)
         SQL = SQL + " ORDER BY L.Produto"
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         If Not (TblCons.EOF) Then
             TblCons.MoveFirst
             While Not (TblCons.EOF)
                 '****************************************************************************************************************
                 Produto = TblCons("Produto")
                 '****************************************************************************************************************
                 Me.Caption = "Ultima Compra Fiscal Produto : " + Produto: DoEvents
                 '****************************************************************************************************************
                 SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEstoqueRel SET " + Chr(13)
                 SQL = SQL + " PUUE = " + MSqlNum(TblCons("Unitario")) + "," + Chr(13)
                 SQL = SQL + " PUUETotal = Estoque * " + MSqlNum(TblCons("Unitario")) + Chr(13)
                 SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                 TblCons.MoveNext
             Wend
         End If
         Set TblCons = Nothing
         '************************************************************************************************************************
         Arquivo.CommitTrans
         '************************************************************************************************************************
         Me.Caption = "Ultima Compra EstMovimento": DoEvents
         '************************************************************************************************************************
         'UNITARIO
         '************************************************************************************************************************
         Arquivo.BeginTrans
         '************************************************************************************************************************
         SQL = " SELECT L.Produto AS Produto,(L.CustoTotal + Icms + PisCofins) / Quantidade AS Unitario" + Chr(13)
         SQL = SQL + "  FROM  EstMovimento L,CadProdutoRel P" + Chr(13)
         SQL = SQL + "  WHERE L.Produto = P.Codigo" + Chr(13)
         SQL = SQL + "  AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + "  AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "  AND   (L.Produto,L.Data) IN (SELECT Produto, MAX(Data)" + Chr(13)
         SQL = SQL + "                               FROM  EstMovimento" + Chr(13)
         SQL = SQL + "                               WHERE Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         SQL = SQL + "                               AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + "                               AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "                               AND   Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         SQL = SQL + "                               GROUP BY Produto" + Chr(13)
         SQL = SQL + "                              )               " + Chr(13)
         SQL = SQL + " AND   L.Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         SQL = SQL + " ORDER BY L.Produto"
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         If Not (TblCons.EOF) Then
             TblCons.MoveFirst
             While Not (TblCons.EOF)
                 '****************************************************************************************************************
                 Produto = TblCons("Produto")
                 '****************************************************************************************************************
                 Me.Caption = "Ultima Compra EstMovimento Produto : " + Produto: DoEvents
                 '****************************************************************************************************************
                 SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEstoqueRel SET " + Chr(13)
                 SQL = SQL + " PUUE = " + MSqlNum(TblCons("Unitario")) + "," + Chr(13)
                 SQL = SQL + " PUUETotal = Estoque * " + MSqlNum(TblCons("Unitario")) + Chr(13)
                 SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                 TblCons.MoveNext
             Wend
         End If
         Set TblCons = Nothing
         '************************************************************************************************************************
         Arquivo.CommitTrans
         '************************************************************************************************************************
         Me.Caption = "Ultima Compra EstMovimentoMor": DoEvents
         '************************************************************************************************************************
         'UNITARIO
         '************************************************************************************************************************
         Arquivo.BeginTrans
         '************************************************************************************************************************
         SQL = " SELECT L.Produto AS Produto,(L.CustoTotal + Icms + PisCofins) / Quantidade AS Unitario" + Chr(13)
         SQL = SQL + "  FROM  EstMovimentoMor L,CadProdutoRel P" + Chr(13)
         SQL = SQL + "  WHERE L.Produto = P.Codigo" + Chr(13)
         SQL = SQL + "  AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + "  AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "  AND   (L.Produto,L.Data) IN (SELECT Produto, MAX(Data)" + Chr(13)
         SQL = SQL + "                               FROM  EstMovimentoMor" + Chr(13)
         SQL = SQL + "                               WHERE Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         SQL = SQL + "                               AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + "                               AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "                               AND   Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         SQL = SQL + "                               GROUP BY Produto" + Chr(13)
         SQL = SQL + "                              )               " + Chr(13)
         SQL = SQL + " AND   L.Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         SQL = SQL + " ORDER BY L.Produto"
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         If Not (TblCons.EOF) Then
             TblCons.MoveFirst
             While Not (TblCons.EOF)
                 '****************************************************************************************************************
                 Produto = TblCons("Produto")
                 '****************************************************************************************************************
                 Me.Caption = "Ultima Compra EstMovimentoMor : " + Produto: DoEvents
                 '****************************************************************************************************************
                 SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEstoqueRel SET " + Chr(13)
                 SQL = SQL + " PUUE = " + MSqlNum(TblCons("Unitario")) + "," + Chr(13)
                 SQL = SQL + " PUUETotal = Estoque * " + MSqlNum(TblCons("Unitario")) + Chr(13)
                 SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                 TblCons.MoveNext
             Wend
         End If
         Set TblCons = Nothing
         '************************************************************************************************************************
         Arquivo.CommitTrans
         '************************************************************************************************************************
         Me.Caption = "Ultima Compra Fiscal-Rede": DoEvents
         '************************************************************************************************************************
         'UNITARIO
         '************************************************************************************************************************
         Arquivo.BeginTrans
         '************************************************************************************************************************
         SQL = " SELECT L.Produto AS Produto,(L.CustoTotal + Icms + PisCofins) / Quantidade AS Unitario" + Chr(13)
         SQL = SQL + "  FROM  LivEstMovimento L,CadProdutoRel P" + Chr(13)
         SQL = SQL + "  WHERE L.Produto = P.Codigo" + Chr(13)
         SQL = SQL + "  AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "  AND   (L.Produto,L.Data) IN (SELECT Produto, MAX(Data)" + Chr(13)
         SQL = SQL + "                               FROM  LivEstMovimento" + Chr(13)
         SQL = SQL + "                               WHERE Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         SQL = SQL + "                               AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "                               AND   Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         SQL = SQL + "                               GROUP BY Produto" + Chr(13)
         SQL = SQL + "                              )               " + Chr(13)
         SQL = SQL + " AND   L.Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         SQL = SQL + " ORDER BY L.Produto"
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         If Not (TblCons.EOF) Then
             TblCons.MoveFirst
             While Not (TblCons.EOF)
                 '****************************************************************************************************************
                 Produto = TblCons("Produto")
                 '****************************************************************************************************************
                 Me.Caption = "Ultima Compra Fiscal-Rede Produto : " + Produto: DoEvents
                 '****************************************************************************************************************
                 SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEstoqueRel SET " + Chr(13)
                 SQL = SQL + " PUUE = " + MSqlNum(TblCons("Unitario")) + "," + Chr(13)
                 SQL = SQL + " PUUETotal = Estoque * " + MSqlNum(TblCons("Unitario")) + Chr(13)
                 SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                 TblCons.MoveNext
             Wend
         End If
         Set TblCons = Nothing
         '************************************************************************************************************************
         Arquivo.CommitTrans
         '************************************************************************************************************************
         Me.Caption = "Ultima Compra EstMovimento-Rede": DoEvents
         '************************************************************************************************************************
         'UNITARIO
         '************************************************************************************************************************
         Arquivo.BeginTrans
         '************************************************************************************************************************
         SQL = " SELECT L.Produto AS Produto,(L.CustoTotal + Icms + PisCofins) / Quantidade AS Unitario" + Chr(13)
         SQL = SQL + "  FROM  EstMovimento L,CadProdutoRel P" + Chr(13)
         SQL = SQL + "  WHERE L.Produto = P.Codigo" + Chr(13)
         SQL = SQL + "  AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "  AND   (L.Produto,L.Data) IN (SELECT Produto, MAX(Data)" + Chr(13)
         SQL = SQL + "                               FROM  EstMovimento" + Chr(13)
         SQL = SQL + "                               WHERE Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         SQL = SQL + "                               AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         SQL = SQL + "                               AND   Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         SQL = SQL + "                               GROUP BY Produto" + Chr(13)
         SQL = SQL + "                              )               " + Chr(13)
         SQL = SQL + " AND   L.Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         SQL = SQL + " ORDER BY L.Produto"
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         If Not (TblCons.EOF) Then
             TblCons.MoveFirst
             While Not (TblCons.EOF)
                 '****************************************************************************************************************
                 Produto = TblCons("Produto")
                 '****************************************************************************************************************
                 Me.Caption = "Ultima Compra EstMovimento-Rede : " + Produto: DoEvents
                 '****************************************************************************************************************
                 SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEstoqueRel SET " + Chr(13)
                 SQL = SQL + " PUUE = " + MSqlNum(TblCons("Unitario")) + "," + Chr(13)
                 SQL = SQL + " PUUETotal = Estoque * " + MSqlNum(TblCons("Unitario")) + Chr(13)
                 SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                 TblCons.MoveNext
             Wend
         End If
         Set TblCons = Nothing
         '************************************************************************************************************************
         Arquivo.CommitTrans
         '************************************************************************************************************************
         '  Me.Caption = "Ultima Compra EstMovimentoMor-Rede":DoEvents
         '************************************************************************************************************************
         '  'UNITARIO
         '************************************************************************************************************************
         '  Arquivo.BeginTrans
         '************************************************************************************************************************
         '  SQL = " SELECT L.Produto AS Produto,(L.CustoTotal + Icms + PisCofins) / Quantidade AS Unitario" + Chr(13)
         '  SQL = SQL + "  FROM  EstMovimentoMor L,CadProdutoRel P" + Chr(13)
         '  SQL = SQL + "  WHERE L.Produto = P.Codigo" + Chr(13)
         '  SQL = SQL + "  AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         '  SQL = SQL + "  AND   (L.Produto,L.Data) IN (SELECT Produto, MAX(Data)" + Chr(13)
         '  SQL = SQL + "                               FROM  EstMovimentoMor" + Chr(13)
         '  SQL = SQL + "                               WHERE Data <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         '  SQL = SQL + "                               AND   Tipo = " + MSqlStr(UCase("COMPRAS")) + Chr(13)
         '  SQL = SQL + "                               AND   Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         '  SQL = SQL + "                               GROUP BY Produto" + Chr(13)
         '  SQL = SQL + "                              )               " + Chr(13)
         '  SQL = SQL + " AND   L.Produto IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         '  SQL = SQL + " ORDER BY L.Produto"
         '  Set TblCons = AbreTabela.SqlSELECT(SQL)
         '  If Not (TblCons.EOF) Then
         '      TblCons.MoveFirst
         '      While Not (TblCons.EOF)
         '************************************************************************************************************************
         '          Produto = TblCons("Produto")
         '************************************************************************************************************************
         '          Me.Caption = "Ultima Compra EstMovimentoMor-Rede : " + Produto:DoEvents
         '************************************************************************************************************************
         '          SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEstoqueRel SET " + Chr(13)
         '          SQL = SQL + " PUUE = " + MSqlNum(TblCons("Unitario")) + "," + Chr(13)
         '          SQL = SQL + " PUUETotal = Estoque * " + MSqlNum(TblCons("Unitario")) + Chr(13)
         '          SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
         '          AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         '          TblCons.MoveNext
         '      Wend
         '  End If
         '  Set TblCons = Nothing
         '************************************************************************************************************************
         '  Arquivo.CommitTrans
         '************************************************************************************************************************
         Me.Caption = "Ultima Compra Reposicao do CadProduto": DoEvents
         '************************************************************************************************************************
         'UNITARIO
         '************************************************************************************************************************
         Arquivo.BeginTrans
         '************************************************************************************************************************
         SQL = " SELECT Codigo AS Produto,Reposicao AS Unitario" + Chr(13)
         SQL = SQL + "  FROM  CadProduto" + Chr(13)
         SQL = SQL + "  WHERE Codigo IN (SELECT Codigo FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel WHERE PUUE = 0)" + Chr(13)
         SQL = SQL + " ORDER BY Codigo"
         Set TblCons = AbreTabela.SqlSELECT(SQL)
         If Not (TblCons.EOF) Then
             TblCons.MoveFirst
             While Not (TblCons.EOF)
                 '****************************************************************************************************************
                 Produto = TblCons("Produto")
                 '****************************************************************************************************************
                 Me.Caption = "Ultima Compra Reposicao do CadProduto : " + Produto: DoEvents
                 '****************************************************************************************************************
                 SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEstoqueRel SET " + Chr(13)
                 SQL = SQL + " PUUE = " + MSqlNum(TblCons("Unitario")) + "," + Chr(13)
                 SQL = SQL + " PUUETotal = Estoque * " + MSqlNum(TblCons("Unitario")) + Chr(13)
                 SQL = SQL + " WHERE Codigo = " + MSqlStr(TblCons("Produto"))
                 AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                 TblCons.MoveNext
             Wend
         End If
         Set TblCons = Nothing
         '************************************************************************************************************************
         Arquivo.CommitTrans
         '************************************************************************************************************************
     End If
     If ChkExistente.Value = 1 Then
         '************************************************************************************************************************
         Me.Caption = "Obtendo os Dados...": DoEvents
         '************************************************************************************************************************
         SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_LivEstoqueRel" + Chr(13)
         SQL = SQL + " SELECT " + Chr(13)
         SQL = SQL + " Codigo," + Chr(13)
         SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
         SQL = SQL + " Estoque," + Chr(13)
         SQL = SQL + " Puue," + Chr(13)
         SQL = SQL + " PuueTotal," + Chr(13)
         SQL = SQL + " Pvv," + Chr(13)
         SQL = SQL + " Iva," + Chr(13)
         SQL = SQL + " ValorIcms" + Chr(13)
         SQL = SQL + " FROM LivCat44" + Chr(13)
         SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + " AND   Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         SQL = SQL + " AND   Codigo IN (" + Chr(13)
         If OptSetor(0) Then
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " P.Codigo" + Chr(13)
            SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento D,CadProdutoSetor V," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
            SQL = SQL + " WHERE P.Codigo = Z.Produto" + Chr(13)
            SQL = SQL + " AND   Z.Atual = D.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Setor = V.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
            If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
            If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
            If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(D.BasedeCalculo,100,'TR',DECODE(D.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Setor") + Chr(13) + Chr(13)
            SQL = SQL + "                 )"
         End If
        '****************************************************************************************************************************
        If OptSetor(1) Then
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " P.Codigo" + Chr(13)
            SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento V," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
            SQL = SQL + " WHERE P.Codigo = Z.Produto" + Chr(13)
            SQL = SQL + " AND   Z.Atual =  V.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
            If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
            If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
            If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
            SQL = SQL + " AND   CASE WHEN DEPARTAMENTOANTATE < " + MSqlDat(CDate(TblWorkEmp("Data") + 1)) + " THEN" + Chr(13)
            SQL = SQL + "            DEPARTAMENTO" + Chr(13)
            SQL = SQL + "       ELSE" + Chr(13)
            SQL = SQL + "            DEPARTAMENTOANT" + Chr(13)
            SQL = SQL + "       END" + Chr(13)
            SQL = SQL + "       IN (" + PLstSel("T", Lista(1), LstTam(1), "R", True) + ")" + Chr(13)
            SQL = SQL + "                 )"
        End If
        '****************************************************************************************************************************
        If OptSetor(2) Then
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " P.Codigo" + Chr(13)
            SQL = SQL + " FROM  CadProduto P,CadProdutoDepartamento V," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
            SQL = SQL + " WHERE P.Codigo = Z.Produto" + Chr(13)
            SQL = SQL + " AND   Z.Atual =  V.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Codigo BETWEEN " + MSqlStr(TxtProMin) + " AND " + MSqlStr(TxtProMax) + Chr(13)
            If OptTipo(0).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("TR") + Chr(13)
            If OptTipo(1).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("IS") + Chr(13)
            If OptTipo(2).Value = True Then SQL = SQL + " AND   DECODE(V.BasedeCalculo,100,'TR',DECODE(V.Isentas,100,'IS','OU')) = " + MSqlStr("OU") + Chr(13)
            SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.CF") + Chr(13) + Chr(13)
            SQL = SQL + "                 )"
        End If
        AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
     Else
            '************************************************************************************************************************
            Me.Caption = "Calculando Imposto...": DoEvents: DoEvents
            '************************************************************************************************************************
             SQL = "SELECT L.ROWID AS ID," + Chr(13)
             SQL = SQL + " L.Codigo AS Codigo," + Chr(13)
             SQL = SQL + " L.Empresa AS Empresa," + Chr(13)
             SQL = SQL + " L.Estoque AS Estoque," + Chr(13)
             SQL = SQL + " L.Puue AS Puue, " + Chr(13)
             SQL = SQL + " L.PuueTotal AS PuueTotal, " + Chr(13)
             SQL = SQL + " L.Pvv AS Pvv, " + Chr(13)
             SQL = SQL + " L.Iva AS Iva, " + Chr(13)
             SQL = SQL + " L.ValorIcms AS ValorIcms," + Chr(13)
             SQL = SQL + " Z.Anterior" + Chr(13)
             SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel L," + "T" + UsuarioCodigo + "_CadProdutoDeptoRel Z" + Chr(13)
             SQL = SQL + " WHERE L.Codigo = Z.Produto" + Chr(13)
             SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
             SQL = SQL + " ORDER BY L.Codigo"
             '****************************************************************************************************************************
             Termometro.Visible = True
             Termometro.Min = 0
             Termometro.Value = 0
             Termometro.Max = PSqlCount(SQL)
             '****************************************************************************************************************************
             TotalIcms = 0
             '****************************************************************************************************************************
             Set TblCons44 = AbreTabela.SqlSELECT(SQL)
             If Not (TblCons44.EOF) Then
                 TblCons44.MoveFirst
                 While Not (TblCons44.EOF)
                     '********************************************************************************************************************
                     Depto = TblCons44("Anterior")
                     SQL = "SELECT Aliquota FROM CadProdutoDepartamento WHERE Codigo = " + MSqlStr(Depto)
                     Set TblConsAliq = AbreTabela.SqlSELECT(SQL)
                     Aliquota = TblConsAliq("Aliquota")
                     Set TblConsAliq = Nothing
                     '********************************************************************************************************************
                     If TipoEmpresa <> "M" Then
                        If TblCons44("PVV") = 0 Then
                            VrlIcms = Int((TblCons44("PUUE") * (TblCons44("IVA") / 100) + TblCons44("PUUE")) * TblCons44("Estoque") * 100 + 0.5) / 100
                        Else
                            VrlIcms = Int((TblCons44("PVV")) * TblCons44("Estoque") * 100 + 0.5) / 100
                        End If
                        Imposto = Int(VrlIcms * Aliquota + 0.5) / 100
                     Else
                        If TblCons44("PVV") = 0 Then
                            VrlIcms = Int((TblCons44("PUUE") * TblCons44("IVA") / 100) * TblCons44("Estoque") * 100 + 0.5) / 100
                        Else
                            VrlIcms = Int((TblCons44("PVV")) * TblCons44("Estoque") * 100 + 0.5) / 100
                        End If
                        Imposto = Int(VrlIcms * Aliquota + 0.5) / 100
                     End If
                     '********************************************************************************************************************
                     SQL = " UPDATE " + "T" + UsuarioCodigo + "_LivEstoqueRel SET ValorIcms = " + MSqlNum(Imposto)
                     SQL = SQL + " WHERE ROWID = " + MSqlStr(TblCons44("ID"))
                     AbreTabela.SqlSELECT (SQL)
                     '********************************************************************************************************************
                     Termometro.Value = Termometro.Value + 1: DoEvents
                     '********************************************************************************************************************
                     TblCons44.MoveNext
                 Wend
             End If
             Set TblCons44 = Nothing
             '********************************************************************************************************************
             Termometro.Visible = False
             '********************************************************************************************************************
     End If
     If ChkArquivar.Value = 1 Then
         '************************************************************************************************************************
         Me.Caption = "Excluindo do Arquivamento dos Dados...": DoEvents: DoEvents
         '************************************************************************************************************************
         SQL = "DELETE LivCat44" + Chr(13)
         SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
         SQL = SQL + " AND   Data    = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Me.Caption = "Arquivando os Dados...": DoEvents
         '************************************************************************************************************************
         SQL = "INSERT INTO  LivCat44" + Chr(13)
         SQL = SQL + " SELECT " + Chr(13)
         SQL = SQL + " Codigo," + Chr(13)
         SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
         SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
         SQL = SQL + " Estoque," + Chr(13)
         SQL = SQL + " Puue," + Chr(13)
         SQL = SQL + " PuueTotal," + Chr(13)
         SQL = SQL + " Pvv," + Chr(13)
         SQL = SQL + " Iva," + Chr(13)
         SQL = SQL + " ValorIcms" + Chr(13)
         SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_LivEstoqueRel"
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
     End If
     '************************************************************************************************************************
     SQL = "DELETE LivCat44" + Chr(13)
     SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
     SQL = SQL + " AND   Data    = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
     SQL = SQL + " AND   ValorIcms <= 0"
     AbreTabela.SqlSELECT (SQL)
     '************************************************************************************************************************
     SQL = "DELETE " + "T" + UsuarioCodigo + "_LivEstoqueRel" + Chr(13)
     SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
     SQL = SQL + " AND   ValorIcms <= 0"
     AbreTabela.SqlSELECT (SQL)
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
 

