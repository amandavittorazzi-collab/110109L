VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCartDocumentoBaixaLocal 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Baixa Automática de Documentos por Local"
   ClientHeight    =   5970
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
   Icon            =   "FrmCartDocumentoBaixaLocal.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5955.112
   ScaleMode       =   0  'User
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   5925
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11430
      _Version        =   65536
      _ExtentX        =   20161
      _ExtentY        =   10451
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
      Begin VB.CommandButton CmdNenhunEspecie 
         BackColor       =   &H8000000D&
         Height          =   350
         Left            =   2355
         Picture         =   "FrmCartDocumentoBaixaLocal.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   2430
         Width           =   350
      End
      Begin VB.CommandButton CmdTodosEspecie 
         BackColor       =   &H8000000D&
         Height          =   350
         Left            =   2355
         Picture         =   "FrmCartDocumentoBaixaLocal.frx":04D4
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   2040
         Width           =   350
      End
      Begin VB.ListBox ListaEmpresa 
         BackColor       =   &H80000018&
         Height          =   1110
         Left            =   50
         Sorted          =   -1  'True
         TabIndex        =   2
         Top             =   495
         Width           =   2500
      End
      Begin VB.ListBox ListaEmpresaSelecionado 
         BackColor       =   &H80000018&
         Height          =   1110
         Left            =   2535
         Sorted          =   -1  'True
         TabIndex        =   4
         Top             =   495
         Width           =   2500
      End
      Begin VB.ListBox ListaEspecie 
         BackColor       =   &H80000018&
         Height          =   1110
         Left            =   50
         Sorted          =   -1  'True
         TabIndex        =   6
         Top             =   1905
         Width           =   2300
      End
      Begin VB.ListBox ListaEspecieSelecionado 
         BackColor       =   &H80000018&
         Height          =   1110
         Left            =   2745
         Sorted          =   -1  'True
         TabIndex        =   10
         Top             =   1905
         Width           =   2315
      End
      Begin VB.ListBox ListaLocalSelecionado 
         BackColor       =   &H80000018&
         Height          =   2580
         Left            =   8450
         Sorted          =   -1  'True
         TabIndex        =   16
         Top             =   495
         Width           =   2990
      End
      Begin VB.ListBox ListaLocal 
         BackColor       =   &H80000018&
         Height          =   2580
         Left            =   5100
         Sorted          =   -1  'True
         TabIndex        =   12
         Top             =   495
         Width           =   2990
      End
      Begin VB.CommandButton CmdTodosLocal 
         BackColor       =   &H8000000D&
         Height          =   350
         Left            =   8080
         Picture         =   "FrmCartDocumentoBaixaLocal.frx":069E
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   1260
         Width           =   350
      End
      Begin VB.CommandButton CmdNenhunLocal 
         BackColor       =   &H8000000D&
         Height          =   350
         Left            =   8080
         Picture         =   "FrmCartDocumentoBaixaLocal.frx":0868
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   1650
         Width           =   350
      End
      Begin VB.CommandButton CmdVisualizar 
         Height          =   800
         Left            =   50
         Picture         =   "FrmCartDocumentoBaixaLocal.frx":0A32
         Style           =   1  'Graphical
         TabIndex        =   35
         ToolTipText     =   "Visualizar"
         Top             =   5000
         Width           =   3750
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   800
         Left            =   7650
         Picture         =   "FrmCartDocumentoBaixaLocal.frx":0D3C
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Sair"
         Top             =   5000
         Width           =   3750
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   800
         Left            =   3850
         Picture         =   "FrmCartDocumentoBaixaLocal.frx":1046
         Style           =   1  'Graphical
         TabIndex        =   36
         ToolTipText     =   "Baixar"
         Top             =   5000
         Width           =   3750
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   180
         Top             =   5460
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
      Begin Threed.SSFrame FraCod 
         Height          =   645
         Left            =   50
         TabIndex        =   20
         Top             =   3450
         Width           =   11340
         _Version        =   65536
         _ExtentX        =   20002
         _ExtentY        =   1138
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
         Begin VB.TextBox TxtVenMax 
            Alignment       =   2  'Center
            ForeColor       =   &H000000C0&
            Height          =   315
            Left            =   9600
            MaxLength       =   10
            TabIndex        =   28
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   24
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1110
            MaxLength       =   10
            TabIndex        =   22
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtVenMin 
            Alignment       =   2  'Center
            ForeColor       =   &H000000C0&
            Height          =   315
            Left            =   7770
            MaxLength       =   10
            TabIndex        =   26
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   9330
            TabIndex        =   27
            Top             =   240
            Width           =   120
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2595
            TabIndex        =   23
            Top             =   240
            Width           =   120
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "EMISSÃO :"
            Height          =   210
            Left            =   180
            TabIndex        =   21
            Top             =   240
            Width           =   780
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "VENCIMENTO :"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   6600
            TabIndex        =   25
            Top             =   240
            Width           =   1065
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   825
         Left            =   50
         TabIndex        =   29
         Top             =   4110
         Width           =   11340
         _Version        =   65536
         _ExtentX        =   20002
         _ExtentY        =   1455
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
         Begin VB.TextBox TxtLocal 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   930
            MaxLength       =   2
            TabIndex        =   31
            ToolTipText     =   "Informe o Local da Baixa que será considerado como Baixado"
            Top             =   180
            Width           =   450
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Movimento do Recebimento :"
            Height          =   210
            Left            =   330
            TabIndex        =   33
            Top             =   480
            Width           =   2625
         End
         Begin VB.Label LblTipoMovimentolDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   3150
            TabIndex        =   34
            Top             =   480
            Width           =   7980
         End
         Begin VB.Label LblLocalDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1410
            TabIndex        =   32
            Top             =   180
            Width           =   9720
         End
         Begin VB.Label LblLocal 
            AutoSize        =   -1  'True
            Caption         =   "&Local :"
            Height          =   210
            Left            =   360
            TabIndex        =   30
            Top             =   180
            Width           =   480
         End
      End
      Begin VB.Label LblDoc 
         Alignment       =   2  'Center
         BackColor       =   &H00C00000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblDoc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   4380
         TabIndex        =   18
         Top             =   3165
         Width           =   2565
      End
      Begin VB.Label LblVencimento 
         Alignment       =   2  'Center
         BackColor       =   &H000000C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblVencimento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   7200
         TabIndex        =   19
         Top             =   3165
         Width           =   4155
      End
      Begin VB.Label LblEmissao 
         Alignment       =   2  'Center
         BackColor       =   &H00008000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblEmissao"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   50
         TabIndex        =   17
         Top             =   3165
         Width           =   4005
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   50
         TabIndex        =   1
         Top             =   255
         Width           =   2505
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "SELECIONADAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   2535
         TabIndex        =   3
         Top             =   255
         Width           =   2505
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "ESPECIE/TIPO"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   50
         TabIndex        =   5
         Top             =   1650
         Width           =   2295
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "SELECIONADAS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   2745
         TabIndex        =   9
         Top             =   1650
         Width           =   2310
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "SELECIONADOS"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   8450
         TabIndex        =   15
         Top             =   255
         Width           =   2990
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "LOCAIS PREVISTO"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   5100
         TabIndex        =   11
         Top             =   255
         Width           =   2990
      End
   End
End
Attribute VB_Name = "FrmCartDocumentoBaixaLocal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim BancoRecebimento As String
Dim Codigo As String
Dim Lista As String
Dim Opcao As Integer
Dim SQLOrdem As String
Dim SqlWhere As String
Dim TipoRecebimento As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6345
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    LblEmissao = ""
    LblDoc = ""
    LblVencimento = ""
    CarregaEmpresa
    CarregaDatas
    Me.Show
End Sub
Private Sub TxtEmiMin_GotFocus()
    TxtEmiMin.SelStart = 0
    TxtEmiMin.SelLength = Len(TxtEmiMin)
End Sub
Private Sub TxtEmiMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TestaDoc: Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiMin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEmiMin: Mascara: TxtEmiMin = MascRet
End Sub
Private Sub TxtEmiMax_GotFocus()
    TxtEmiMax.SelStart = 0
    TxtEmiMax.SelLength = Len(TxtEmiMax)
End Sub
Private Sub TxtEmiMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TestaDoc: Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiMax_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtEmiMax: Mascara: TxtEmiMax = MascRet
End Sub
Private Sub TxtVenMin_GotFocus()
    If TxtVenMin = "" Or Val(TxtVenMin) = 0 Then
        TxtVenMin = CStr(TblWorkEmp("Data"))
    End If
    TxtVenMin.SelStart = 0
    TxtVenMin.SelLength = Len(TxtVenMin)
    TxtVenMin.BackColor = &H80000016
End Sub
Private Sub TxtVenMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVenMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TestaDoc: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVenMin_LostFocus()
    TxtVenMin.BackColor = &H80000005
    If Len(TxtVenMin) <> 0 Then
        Set Foco = Me.TxtVenMin
        MascTip = "##/##/####": MascCpo = TxtVenMin: Mascara: TxtVenMin = MascRet
    End If
End Sub
Private Sub TxtVenMax_GotFocus()
    If TxtVenMax = "" Or Val(TxtVenMax) = 0 Then
        TxtVenMax = CStr(TblWorkEmp("Data"))
    End If
    TxtVenMax.SelStart = 0
    TxtVenMax.SelLength = Len(TxtVenMax)
    TxtVenMax.BackColor = &H80000016
End Sub
Private Sub TxtVenMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVenMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": TestaDoc: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVenMax_LostFocus()
    TxtVenMax.BackColor = &H80000005
    If Len(TxtVenMax) <> 0 Then
        Set Foco = Me.TxtVenMax
        MascTip = "##/##/####": MascCpo = TxtVenMax: Mascara: TxtVenMax = MascRet
    End If
End Sub
Private Sub TestaDoc()
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM CartDocumento " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEspecieSelecionado, 2, "L", False, "Especie") + Chr(13)
    SQL = SQL + PLstSel("A", ListaLocalSelecionado, 2, "L", False, "Local") + Chr(13)
    SQL = SQL + " AND   Pagamento IS NULL"
    SQL = SQL + " AND   Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
    SQL = SQL + " AND   Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblDoc = "DOCS.ABERTO : " + CStr(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub TxtLocal_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtLocal.SelStart = 0
    TxtLocal.SelLength = Len(TxtLocal)
    TxtLocal.BackColor = &H80000016
End Sub
Private Sub TxtLocal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtLocal = ""
        FocoPoint = True
        Set Foco = Me.TxtLocal
        Transfer = TblWorkEmp("Empresa")
        FrmGridCadLocCobranca.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLocal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLocal_LostFocus()
    TxtLocal.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtLocal) <> 0 Then
        MascTip = "##": MascCpo = TxtLocal: Mascara: TxtLocal = MascRet
        DescricaoLocal
    End If
End Sub
Private Sub DescricaoLocal()
    SQL = " SELECT * FROM CadLocCobranca" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtLocal) + Chr(13)
    SQL = SQL + " AND   (" + Chr(13)
    SQL = SQL + "         Banco IN (SELECT Codigo FROM CadBanco " + Vinculo_GrupoEmpresa("WHERE", "Empresa", "Financeiro", TblWorkEmp("Empresa")) + ")"
    SQL = SQL + "         OR" + Chr(13)
    SQL = SQL + "         Banco =  '000'" + Chr(13)
    SQL = SQL + "        )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TipoRecebimento = TblCons("TipoRecebimento")
        BancoRecebimento = TblCons("Banco")
        SQL = " SELECT Nome FROM CadBanco" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(BancoRecebimento) + Chr(13)
        Set TblConsBco = AbreTabela.SqlSELECT(SQL)
        LblLocalDescricao.Caption = TblCons("Nome") + " Banco : " + BancoRecebimento + "-" + TblConsBco("Nome")
        Set TblConsBco = Nothing
        SQL = " SELECT Nome FROM CadTipoMovimento" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoRecebimento) + Chr(13)
        Set TblConsTm = AbreTabela.SqlSELECT(SQL)
        LblTipoMovimentolDescricao.Caption = TipoRecebimento + "-" + TblConsTm("Nome")
        Set TblConsTm = Nothing
    Else
        LblLocalDescricao.Caption = ""
        If TxtLocal <> "" Then
            MsgBox "LOCAL NÃO CADASTRADO OU VINCULADO A EMPRESA", vbExclamation, "Atenção !!!"
            TxtLocal.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub

Private Sub CarregaEmpresa()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    TxtLocal = ""
    LblLocalDescricao = ""
    LblTipoMovimentolDescricao = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaEspecie()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT Especie FROM CartDocumento " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND   Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
    SQL = SQL + " AND   Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
    SQL = SQL + " GROUP BY Especie"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Nome FROM CobDocTipo "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + MSqlStr(TblCons("Especie"))
            Set TblConsEsp = AbreTabela.SqlSELECT(SQL)
            ListaEspecie.AddItem (TblCons("Especie") + "-" + TblConsEsp("Nome"))
            Set TblConsAss = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    '****************************************************************************************************************************
    TxtLocal = ""
    LblLocalDescricao = ""
    LblTipoMovimentolDescricao = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaLocal()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaLocal.Clear
    ListaLocalSelecionado.Clear
    '****************************************************************************************************************************
    If ListaEspecieSelecionado.ListCount = 0 Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT Local FROM CartDocumento " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEspecieSelecionado, 2, "L", False, "Especie") + Chr(13)
    SQL = SQL + " AND   Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
    SQL = SQL + " AND   Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
    SQL = SQL + " GROUP BY Local"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT Nome ,Banco FROM CadLocCobranca"
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + AspTip + TblCons("Local") + AspTip
            Set TblConsAss = AbreTabela.SqlSELECT(SQL)
            ListaLocal.AddItem (TblCons("Local") + "/" + TblConsAss("Banco") + "-" + TblConsAss("Nome"))
            Set TblConsAss = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
100
    If ListaLocalSelecionado.ListCount = 0 Then
        LblEmissao = ""
        LblDoc = ""
        LblVencimento = ""
    End If
    '****************************************************************************************************************************
    TxtLocal = ""
    LblLocalDescricao = ""
    LblTipoMovimentolDescricao = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaDatas()
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT MIN(Emissao),MAX(Emissao) FROM CartDocumento " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEspecieSelecionado, 2, "L", False, "Especie") + Chr(13)
    SQL = SQL + PLstSel("A", ListaLocalSelecionado, 2, "L", False, "Local") + Chr(13)
    SQL = SQL + " AND   Pagamento IS NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEmiMin = MNull(TblCons(0))
    TxtEmiMax = MNull(TblCons(1))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT MIN(Vencimento),MAX(Vencimento) FROM CartDocumento " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEspecieSelecionado, 2, "L", False, "Especie") + Chr(13)
    SQL = SQL + PLstSel("A", ListaLocalSelecionado, 2, "L", False, "Local") + Chr(13)
    SQL = SQL + " AND   Pagamento IS NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TxtVenMin = MNull(TblCons(0))
    TxtVenMax = MNull(TblCons(1))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    LblEmissao = "EMISSÃO : " + TxtEmiMin + " A " + TxtEmiMax
    LblVencimento = "VENCIMENTO : " + TxtVenMin + " A " + TxtVenMax
    TestaDoc
    '****************************************************************************************************************************
    If ListaLocalSelecionado.ListCount = 0 Then
        LblEmissao = ""
        LblDoc = ""
        LblVencimento = ""
    End If
    '****************************************************************************************************************************
    TxtLocal = ""
    LblLocalDescricao = ""
    LblTipoMovimentolDescricao = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    ListaLocal.Clear
    ListaLocalSelecionado.Clear
    ListaEmpresaSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    CarregaDatas
    CarregaEspecie
    CarregaLocal
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    ListaLocal.Clear
    ListaLocalSelecionado.Clear
    ListaEmpresa.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    CarregaDatas
    CarregaEspecie
    CarregaLocal
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub ListaEspecie_DblClick()
    Lista = ListaEspecie
    If Lista = "" Then Exit Sub
    ListaLocal.Clear
    ListaLocalSelecionado.Clear
    ListaEspecieSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEspecie.ListCount - 1
        If ListaEspecie.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEspecie.List(A)
        End If
    Next A
    ListaEspecie.Clear
    For A = 1 To AA
        ListaEspecie.AddItem (Cpo(A))
    Next A
    CarregaDatas
    CarregaLocal
    ListaEspecie.SetFocus
End Sub
Private Sub ListaEspecieSelecionado_DblClick()
    Lista = ListaEspecieSelecionado
    If Lista = "" Then Exit Sub
    ListaLocal.Clear
    ListaLocalSelecionado.Clear
    ListaEspecie.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        If ListaEspecieSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEspecieSelecionado.List(A)
        End If
    Next A
    ListaEspecieSelecionado.Clear
    For A = 1 To AA
        ListaEspecieSelecionado.AddItem (Cpo(A))
    Next A
    CarregaDatas
    CarregaLocal
    ListaEspecieSelecionado.SetFocus
End Sub
Private Sub CmdTodosEspecie_Click()
    For A = 0 To ListaEspecie.ListCount - 1
        ListaEspecieSelecionado.AddItem (ListaEspecie.List(A))
    Next A
    ListaEspecie.Clear
    CarregaDatas
    CarregaLocal
    ListaEspecieSelecionado.SetFocus
End Sub
Private Sub CmdNenhunEspecie_Click()
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        ListaEspecie.AddItem (ListaEspecieSelecionado.List(A))
    Next A
    ListaEspecieSelecionado.Clear
    CarregaDatas
    CarregaLocal
    ListaEspecie.SetFocus
End Sub
Private Sub ListaLocal_DblClick()
    Lista = ListaLocal
    If Lista = "" Then Exit Sub
    ListaLocalSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaLocal.ListCount - 1
        If ListaLocal.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaLocal.List(A)
        End If
    Next A
    ListaLocal.Clear
    For A = 1 To AA
        ListaLocal.AddItem (Cpo(A))
    Next A
    If ListaLocalSelecionado.ListCount = 0 Then
        LblEmissao = ""
        LblDoc = ""
        LblVencimento = ""
    End If
    CarregaDatas
    ListaLocal.SetFocus
End Sub
Private Sub ListaLocalSelecionado_DblClick()
    Lista = ListaLocalSelecionado
    If Lista = "" Then Exit Sub
    ListaLocal.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaLocalSelecionado.ListCount - 1
        If ListaLocalSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaLocalSelecionado.List(A)
        End If
    Next A
    ListaLocalSelecionado.Clear
    For A = 1 To AA
        ListaLocalSelecionado.AddItem (Cpo(A))
    Next A
    If ListaLocalSelecionado.ListCount = 0 Then
        LblEmissao = ""
        LblDoc = ""
        LblVencimento = ""
    End If
    CarregaDatas
    ListaLocalSelecionado.SetFocus
End Sub
Private Sub CmdTodosLocal_Click()
    For A = 0 To ListaLocal.ListCount - 1
        ListaLocalSelecionado.AddItem (ListaLocal.List(A))
    Next A
    ListaLocal.Clear
    If ListaLocalSelecionado.ListCount = 0 Then
        LblEmissao = ""
        LblDoc = ""
        LblVencimento = ""
    End If
        CarregaDatas
    ListaLocalSelecionado.SetFocus
End Sub
Private Sub CmdNenhunLocal_Click()
    For A = 0 To ListaLocalSelecionado.ListCount - 1
        ListaLocal.AddItem (ListaLocalSelecionado.List(A))
    Next A
    ListaLocalSelecionado.Clear
    If ListaLocalSelecionado.ListCount = 0 Then
        LblEmissao = ""
        LblDoc = ""
        LblVencimento = ""
    End If
    CarregaDatas
    ListaLocal.SetFocus
End Sub
Private Sub CmdVisualizar_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Empresa ...", vbExclamation, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    If ListaEspecieSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Especie ...", vbExclamation, "Atenção   !!!"
        ListaEspecie.SetFocus
        Exit Sub
    End If
    If ListaLocalSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Local ...", vbExclamation, "Atenção   !!!"
        ListaLocal.SetFocus
        Exit Sub
    End If
    If TxtVenMax = "" Then
        MsgBox "Verifique Datas sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtVenMin.SetFocus
        Exit Sub
    End If
    If TxtLocal = "" Then
        MsgBox "Verifique Local sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtLocal.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) AS RegistroS FROM CartDocumento " + Chr(13)
    SQL = SQL + " WHERE Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
    SQL = SQL + " AND   Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEspecieSelecionado, 2, "L", False, "Especie") + Chr(13)
    SQL = SQL + PLstSel("A", ListaLocalSelecionado, 2, "L", False, "Local") + Chr(13)
    SQL = SQL + " AND   Pagamento IS NULL " + Chr(13)
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Screen.MousePointer = 0
    If TblCons("Registros") = 0 Then
        Screen.MousePointer = 0
        MsgBox "Não existe registros para este filtro  a serem baixado ...", vbExclamation, "Atenção !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CartDocumentoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CartDocumentoRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  CartDocumento " + Chr(13)
    SQL = SQL + " WHERE Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
    SQL = SQL + " AND   Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEspecieSelecionado, 2, "L", False, "Especie") + Chr(13)
    SQL = SQL + PLstSel("A", ListaLocalSelecionado, 2, "L", False, "Local") + Chr(13)
    SQL = SQL + " AND   Pagamento IS NULL " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CartDocumentoBaixaLocal.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório de Documentos a serem Baixados por Local"
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Empresa ...", vbExclamation, "Atenção   !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    If ListaEspecieSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Especie ...", vbExclamation, "Atenção   !!!"
        ListaEspecie.SetFocus
        Exit Sub
    End If
    If ListaLocalSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Local ...", vbExclamation, "Atenção   !!!"
        ListaLocal.SetFocus
        Exit Sub
    End If
    If TxtVenMax = "" Then
        MsgBox "Verifique Datas sem preenchimento ...", vbExclamation, "Atenção   !!!"
        Vencimento.SetFocus
        Exit Sub
    End If
    If TxtLocal = "" Then
        MsgBox "Verifique Local sem preenchimento ...", vbExclamation, "Atenção   !!!"
        TxtLocal.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    SQL = "SELECT COUNT(*) AS RegistroS FROM CartDocumento " + Chr(13)
    SQL = SQL + " WHERE Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
    SQL = SQL + " AND   Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEspecieSelecionado, 2, "L", False, "Especie") + Chr(13)
    SQL = SQL + PLstSel("A", ListaLocalSelecionado, 2, "L", False, "Local") + Chr(13)
    SQL = SQL + " AND   Pagamento IS NULL " + Chr(13)
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Screen.MousePointer = 0
    If TblCons("Registros") = 0 Then
        Screen.MousePointer = 0
        MsgBox "Não existe registros para este filtro  a serem baixado ...", vbExclamation, "Atenção !!!"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "UPDATE CartDocumento SET " + Chr(13)
    SQL = SQL + " Local = " + MSqlStr(TxtLocal) + " , " + Chr(13)
    SQL = SQL + " TipoRecebimento = " + MSqlStr(TipoRecebimento) + " , " + Chr(13)
    SQL = SQL + " Pagamento = " + MSqlDat(TblWorkEmp("Data")) + " , " + Chr(13)
    SQL = SQL + " ValorPago = Valor , " + Chr(13)
    SQL = SQL + " ValorJuros  = " + MSqlStr("0") + " , " + Chr(13)
    SQL = SQL + " ValorDescontos  = " + MSqlStr("0") + " " + Chr(13)
    SQL = SQL + " WHERE Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax) + Chr(13)
    SQL = SQL + " AND   Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax) + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", ListaEspecieSelecionado, 2, "L", False, "Especie") + Chr(13)
    SQL = SQL + PLstSel("A", ListaLocalSelecionado, 2, "L", False, "Local") + Chr(13)
    SQL = SQL + " AND   Pagamento IS NULL "
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    Screen.MousePointer = 0
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
