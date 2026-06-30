VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmRelCadDestinatario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação do Cadastro de Devedores"
   ClientHeight    =   6510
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
   Icon            =   "FrmRelCadDestinatario.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6465
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11404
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
      Begin VB.ListBox Lista 
         BackColor       =   &H00E3FDFB&
         Height          =   3900
         Index           =   1
         Left            =   5790
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   34
         Top             =   615
         Width           =   5480
      End
      Begin VB.CommandButton CmdLista 
         Height          =   320
         Index           =   11
         Left            =   10290
         Picture         =   "FrmRelCadDestinatario.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Classificar"
         Top             =   285
         Width           =   320
      End
      Begin VB.CommandButton CmdLista 
         Height          =   320
         Index           =   12
         Left            =   10620
         Picture         =   "FrmRelCadDestinatario.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   285
         Width           =   320
      End
      Begin VB.CommandButton CmdLista 
         Height          =   320
         Index           =   13
         Left            =   10935
         Picture         =   "FrmRelCadDestinatario.frx":149E
         Style           =   1  'Graphical
         TabIndex        =   31
         ToolTipText     =   "Filtrar"
         Top             =   285
         Width           =   320
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   1020
         Left            =   300
         Picture         =   "FrmRelCadDestinatario.frx":1D68
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   5220
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   1020
         Left            =   6210
         Picture         =   "FrmRelCadDestinatario.frx":2D12
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   5220
         Width           =   5000
      End
      Begin Threed.SSFrame FraData 
         Height          =   1605
         Left            =   650
         TabIndex        =   7
         Top             =   3315
         Width           =   4380
         _Version        =   65536
         _ExtentX        =   7726
         _ExtentY        =   2822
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
         Begin VB.TextBox TxtEmpIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1800
            MaxLength       =   2
            TabIndex        =   9
            Top             =   120
            Width           =   600
         End
         Begin VB.TextBox TxtEmpFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3300
            MaxLength       =   2
            TabIndex        =   11
            Top             =   120
            Width           =   600
         End
         Begin VB.TextBox TxtLocIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1800
            MaxLength       =   2
            TabIndex        =   25
            Top             =   1240
            Width           =   600
         End
         Begin VB.TextBox TxtLocFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3300
            MaxLength       =   2
            TabIndex        =   27
            Top             =   1240
            Width           =   600
         End
         Begin VB.TextBox TxtCond2Ini 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1800
            MaxLength       =   2
            TabIndex        =   21
            Top             =   960
            Width           =   600
         End
         Begin VB.TextBox TxtCond2Fin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3300
            MaxLength       =   2
            TabIndex        =   23
            Top             =   960
            Width           =   600
         End
         Begin VB.TextBox TxtCond1Ini 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1800
            MaxLength       =   2
            TabIndex        =   17
            Top             =   680
            Width           =   600
         End
         Begin VB.TextBox TxtCond1Fin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3300
            MaxLength       =   2
            TabIndex        =   19
            Top             =   680
            Width           =   600
         End
         Begin VB.TextBox TxtAssIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1800
            MaxLength       =   4
            TabIndex        =   13
            Top             =   400
            Width           =   600
         End
         Begin VB.TextBox TxtAssFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3300
            MaxLength       =   4
            TabIndex        =   15
            Top             =   400
            Width           =   600
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Empresa :"
            Height          =   195
            Left            =   200
            TabIndex        =   8
            Top             =   120
            Width           =   705
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "a"
            Height          =   195
            Left            =   2700
            TabIndex        =   10
            Top             =   120
            Width           =   90
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Local Cobrança :"
            Height          =   195
            Left            =   200
            TabIndex        =   24
            Top             =   1240
            Width           =   1215
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "a"
            Height          =   195
            Left            =   2700
            TabIndex        =   26
            Top             =   1240
            Width           =   90
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Condição 2 :"
            Height          =   195
            Left            =   200
            TabIndex        =   20
            Top             =   960
            Width           =   900
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "a"
            Height          =   195
            Left            =   2700
            TabIndex        =   22
            Top             =   960
            Width           =   90
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Condição 1 :"
            Height          =   195
            Left            =   200
            TabIndex        =   16
            Top             =   680
            Width           =   900
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "a"
            Height          =   195
            Left            =   2700
            TabIndex        =   18
            Top             =   680
            Width           =   90
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Associado :"
            Height          =   195
            Left            =   200
            TabIndex        =   12
            Top             =   400
            Width           =   825
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "a"
            Height          =   195
            Left            =   2700
            TabIndex        =   14
            Top             =   400
            Width           =   90
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   300
         Top             =   5640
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
      Begin Threed.SSFrame SSFrame3 
         Height          =   495
         Left            =   650
         TabIndex        =   3
         Top             =   2730
         Width           =   4380
         _Version        =   65536
         _ExtentX        =   7726
         _ExtentY        =   873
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
         Begin Threed.SSOption OptImpAtivo 
            Height          =   195
            Left            =   360
            TabIndex        =   4
            Top             =   180
            Width           =   1035
            _Version        =   65536
            _ExtentX        =   1826
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Ativos"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSOption OptImpInativo 
            Height          =   195
            Left            =   1500
            TabIndex        =   5
            Top             =   180
            Width           =   735
            _Version        =   65536
            _ExtentX        =   1296
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Inativo"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptImpGeral 
            Height          =   195
            Left            =   3000
            TabIndex        =   6
            Top             =   180
            Width           =   675
            _Version        =   65536
            _ExtentX        =   1191
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Geral"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   2535
         Left            =   650
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   180
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   4471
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
            Height          =   2040
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin VB.Image ImgLista 
         Height          =   270
         Index           =   1
         Left            =   11190
         Picture         =   "FrmRelCadDestinatario.frx":301C
         Stretch         =   -1  'True
         Top             =   6210
         Visible         =   0   'False
         Width           =   270
      End
      Begin VB.Image ImgLista 
         Height          =   270
         Index           =   0
         Left            =   10950
         Picture         =   "FrmRelCadDestinatario.frx":38E6
         Stretch         =   -1  'True
         Top             =   6210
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
         Height          =   315
         Index           =   1
         Left            =   5790
         TabIndex        =   35
         Top             =   270
         Width           =   4400
      End
      Begin VB.Label LblDisp 
         Alignment       =   2  'Center
         BackColor       =   &H00E3FDFB&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   5790
         TabIndex        =   30
         Top             =   4620
         Width           =   5480
      End
   End
End
Attribute VB_Name = "FrmRelCadDestinatario"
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
'*********************************************************************************************************************************
Dim Titulo As String
Dim Codigo As String
Dim RedutorIni As String
Dim RedutorFim As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    Analise
    Relatorios
End Sub
    '****************************************************************************************************************************
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Print #1, "Simples                                 CadDevSimples.Rpt"
        Print #1, "Nome/Código                             CadDevNomeCod.Rpt"
        Print #1, "Local de Cobrança                       CadDevLocal.Rpt"
        Print #1, "Geral                                   CadDevGeral.Rpt"
        Print #1, "Fone/Razão                              CadDevFoneRazao.Rpt"
        Print #1, "Fone/Fantasia                           CadDevFoneFantasia.Rpt"
        Print #1, "Conceito                                CadDevConceito.Rpt"
        Print #1, "Cnpj/IE/Código                          CadDevCnpjIECod.Rpt"
        Print #1, "Cnpj/IE/Alfabético                      CadDevCnpjIE.Rpt"
        Print #1, "Fisica/Juridica                         CadDevFisJur.Rpt"
        Print #1, "Associado                               CadDevAssociado.Rpt"
        Print #1, "Condicão 1                              CadDevCond1.Rpt"
        Print #1, "Condição 2                              CadDevCond2.Rpt"
        Print #1, "Alfabético                              CadDevAlfa.Rpt"
        Print #1, "Rating                                  CadDevRating.Rpt"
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
    '*******************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Tipo":         LstTam(LstMax) = 2
    '*******************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
End Sub
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Analise()
    '*******************************************
    Screen.MousePointer = vbHourglass
    '*******************************************
    On Error Resume Next
    '*******************************************
    SQL = " SELECT Min(Empresa) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEmpIni = TblCons("Resultado")
    Set TblCons = Nothing
    '*******************************************
    SQL = " SELECT Max(Empresa) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEmpFin = TblCons("Resultado")
    Set TblCons = Nothing
    '*******************************************
    '*******************************************
    SQL = " SELECT Min(Associado) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtAssIni = TblCons("Resultado")
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '*******************************************
    SQL = " SELECT Max(Associado) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtAssFin = TblCons("Resultado")
    Set TblCons = Nothing
    '*******************************************
    '*******************************************
    SQL = " SELECT Min(Condicao1) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtCond1Ini = TblCons("Resultado")
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '*******************************************
    SQL = " SELECT Max(Condicao1) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtCond1Fin = TblCons("Resultado")
    Set TblCons = Nothing
    '*******************************************
    '*******************************************
    SQL = " SELECT Min(Condicao2) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtCond2Ini = TblCons("Resultado")
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '*******************************************
    SQL = " SELECT Max(Condicao2) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtCond2Fin = TblCons("Resultado")
    Set TblCons = Nothing
    '*******************************************
    SQL = " SELECT Min(Local) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtLocIni = TblCons("Resultado")
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '*******************************************
    SQL = " SELECT Max(Local) AS Resultado FROM CadDestinatario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtLocFin = TblCons("Resultado")
    Set TblCons = Nothing
    '*******************************************
    TxtEmiIni.SetFocus
End Sub

Private Sub OptImpInativo_Click(Value As Integer)
    CarregaLista (1)
End Sub
Private Sub TxtEmpIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEmpIni.SelStart = 0
    TxtEmpIni.SelLength = Len(TxtEmpIni)
    TxtEmpIni.BackColor = &H80000016
End Sub
Private Sub TxtEmpIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpIni = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpIni
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEmpIni_LostFocus()
    MensStatusBar ""
    If Len(TxtEmpIni) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpIni: Mascara: TxtEmpIni = MascRet
    End If
    TxtEmpIni.BackColor = &H80000005
End Sub
Private Sub TxtEmpFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEmpFin.SelStart = 0
    TxtEmpFin.SelLength = Len(TxtEmpFin)
    TxtEmpFin.BackColor = &H80000016
End Sub
Private Sub TxtEmpFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpFin = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpFin
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEmpFin_LostFocus()
    MensStatusBar ""
    If Len(TxtEmpFin) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpFin: Mascara: TxtEmpFin = MascRet
    End If
    TxtEmpFin.BackColor = &H80000005
End Sub
Private Sub TxtAssIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAssIni.SelStart = 0
    TxtAssIni.SelLength = Len(TxtAssIni)
    TxtAssIni.BackColor = &H80000016
End Sub
Private Sub TxtAssIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAssIni = ""
        FocoPoint = True
        Set Foco = Me.TxtAssIni
        Transfer = "": FrmGridCadAssociado.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAssIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtAssIni_LostFocus()
    MensStatusBar ""
    If Len(TxtAssIni) <> 0 Then
        MascTip = "####": MascCpo = TxtAssIni: Mascara: TxtAssIni = MascRet
    End If
    TxtAssIni.BackColor = &H80000005
End Sub
Private Sub TxtAssFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAssFin.SelStart = 0
    TxtAssFin.SelLength = Len(TxtAssFin)
    TxtAssFin.BackColor = &H80000016
End Sub
Private Sub TxtAssFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAssFin = ""
        FocoPoint = True
        Set Foco = Me.TxtAssFin
        Transfer = "": FrmGridCadAssociado.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAssFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtAssFin_LostFocus()
    MensStatusBar ""
    If Len(TxtAssFin) <> 0 Then
        MascTip = "####": MascCpo = TxtAssFin: Mascara: TxtAssFin = MascRet
    End If
    TxtAssFin.BackColor = &H80000005
End Sub
Private Sub TxtCond1Ini_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCond1Ini.SelStart = 0
    TxtCond1Ini.SelLength = Len(TxtCond1Ini)
    TxtCond1Ini.BackColor = &H80000016
End Sub
Private Sub TxtCond1Ini_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCond1Ini = ""
        FocoPoint = True
        Set Foco = Me.TxtCond1Ini
        FrmGridRecStatus.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCond1Ini_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCond1Ini_LostFocus()
    MensStatusBar ""
    If Len(TxtCond1Ini) <> 0 Then
        MascTip = "##": MascCpo = TxtCond1Ini: Mascara: TxtCond1Ini = MascRet
    End If
    TxtCond1Ini.BackColor = &H80000005
End Sub
Private Sub TxtCond1Fin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCond1Fin.SelStart = 0
    TxtCond1Fin.SelLength = Len(TxtCond1Fin)
    TxtCond1Fin.BackColor = &H80000016
End Sub
Private Sub TxtCond1Fin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCond1Fin = ""
        FocoPoint = True
        Set Foco = Me.TxtCond1Fin
        FrmGridRecStatus.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCond1Fin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCond1Fin_LostFocus()
    MensStatusBar ""
    If Len(TxtCond1Fin) <> 0 Then
        MascTip = "##": MascCpo = TxtCond1Fin: Mascara: TxtCond1Fin = MascRet
    End If
    TxtCond1Fin.BackColor = &H80000005
End Sub
Private Sub TxtCond2Ini_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCond2Ini.SelStart = 0
    TxtCond2Ini.SelLength = Len(TxtCond2Ini)
    TxtCond2Ini.BackColor = &H80000016
End Sub
Private Sub TxtCond2Ini_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCond2Ini = ""
        FocoPoint = True
        Set Foco = Me.TxtCond2Ini
        FrmGridRecStatus.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCond2Ini_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCond2Ini_LostFocus()
    MensStatusBar ""
    If Len(TxtCond2Ini) <> 0 Then
        MascTip = "##": MascCpo = TxtCond2Ini: Mascara: TxtCond2Ini = MascRet
    End If
    TxtCond2Ini.BackColor = &H80000005
End Sub
Private Sub TxtCond2Fin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCond2Fin.SelStart = 0
    TxtCond2Fin.SelLength = Len(TxtCond2Fin)
    TxtCond2Fin.BackColor = &H80000016
End Sub
Private Sub TxtCond2Fin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCond2Fin = ""
        FocoPoint = True
        Set Foco = Me.TxtCond2Fin
        FrmGridRecStatus.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCond2Fin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCond2Fin_LostFocus()
    MensStatusBar ""
    If Len(TxtCond2Fin) <> 0 Then
        MascTip = "##": MascCpo = TxtCond2Fin: Mascara: TxtCond2Fin = MascRet
    End If
    TxtCond2Fin.BackColor = &H80000005
End Sub
Private Sub TxtLocIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtLocIni.SelStart = 0
    TxtLocIni.SelLength = Len(TxtLocIni)
    TxtLocIni.BackColor = &H80000016
End Sub
Private Sub TxtLocIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtLocIni = ""
        FocoPoint = True
        Set Foco = Me.TxtLocIni
        FrmGridRecStatus.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLocIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLocIni_LostFocus()
    MensStatusBar ""
    If Len(TxtLocIni) <> 0 Then
        MascTip = "##": MascCpo = TxtLocIni: Mascara: TxtLocIni = MascRet
    End If
    TxtLocIni.BackColor = &H80000005
End Sub
Private Sub TxtLocFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtLocFin.SelStart = 0
    TxtLocFin.SelLength = Len(TxtLocFin)
    TxtLocFin.BackColor = &H80000016
End Sub
Private Sub TxtLocFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtLocFin = ""
        FocoPoint = True
        Set Foco = Me.TxtLocFin
        FrmGridRecStatus.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLocFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": CarregaLista (1)
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLocFin_LostFocus()
    MensStatusBar ""
    If Len(TxtLocFin) <> 0 Then
        MascTip = "##": MascCpo = TxtLocFin: Mascara: TxtLocFin = MascRet
    End If
    TxtLocFin.BackColor = &H80000005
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
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " T.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " T.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadDestinatario D,CadDestinatarioTipo T" + Chr(13)
        SQL = SQL + " WHERE D.Tipo = T.Codigo" + Chr(13)
        '*************************************************************************************
        SQL = SQL + " AND   D.Empresa BETWEEN " + MSqlStr(TxtEmpIni) + " AND " + MSqlStr(TxtEmpFin) + Chr(13)
        SQL = SQL + " AND   D.Associado BETWEEN " + MSqlStr(TxtAssIni) + " AND " + MSqlStr(TxtAssFin) + Chr(13)
        SQL = SQL + " AND   D.Condicao1 BETWEEN " + MSqlStr(TxtCond1Ini) + " AND " + MSqlStr(TxtCond1Fin) + Chr(13)
        '*************************************************************************************
        SQL = SQL + " AND   D.Condicao2 BETWEEN " + MSqlStr(TxtCond2Ini) + " AND " + MSqlStr(TxtCond2Fin) + Chr(13)
        '*************************************************************************************
        SQL = SQL + " AND   D.Local BETWEEN " + MSqlStr(TxtLocIni) + " AND " + MSqlStr(TxtLocFin) + Chr(13)
        '*************************************************************************************
        If OptImpAtivo = True Then
            SQL = SQL + " AND   D.Ativo = " + MSqlStr("X") + Chr(13)
        End If
        If OptImpInativo = True Then
            SQL = SQL + " AND   D.Ativo IS NULL" + Chr(13)
        End If
        SQL = SQL + " GROUP BY T.Codigo,T.Nome"
        SQL = SQL + " ORDER BY T.Codigo,T.Nome"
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
    FrmCadDestinatario.Show
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadDestinatarioRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CadDestinatarioRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadDestinatario " + Chr(13)
    '*************************************************************************************
    SQL = SQL + " WHERE Empresa BETWEEN " + MSqlStr(TxtEmpIni) + " AND " + MSqlStr(TxtEmpFin) + Chr(13)
    SQL = SQL + " AND   Associado BETWEEN " + MSqlStr(TxtAssIni) + " AND " + MSqlStr(TxtAssFin) + Chr(13)
    SQL = SQL + " AND   Condicao1 BETWEEN " + MSqlStr(TxtCond1Ini) + " AND " + MSqlStr(TxtCond1Fin) + Chr(13)
    SQL = SQL + " AND   Condicao2 BETWEEN " + MSqlStr(TxtCond2Ini) + " AND " + MSqlStr(TxtCond2Fin) + Chr(13)
    SQL = SQL + " AND   Local BETWEEN " + MSqlStr(TxtLocIni) + " AND " + MSqlStr(TxtLocFin) + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "Tipo") + Chr(13)
    '*************************************************************************************
    If OptImpAtivo = True Then
        SQL = SQL + " AND   Ativo = " + MSqlStr("X") + Chr(13)
    End If
    If OptImpInativo = True Then
        SQL = SQL + " AND   Ativo IS NULL" + Chr(13)
    End If
    '*************************************************************************************
     AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = UCase("Gerando Relatorio...")
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";PWD=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + Trim(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)) + ".Rpt"
    Imprimir.WindowTitle = "PedidoS De CompraS"
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************

End Sub

