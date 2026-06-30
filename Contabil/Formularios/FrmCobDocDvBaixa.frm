VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCobDocDvBaixa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Baixa Individual de Documentos DV"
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
   Icon            =   "FrmCobDocDvBaixa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   6255
      Left            =   30
      TabIndex        =   0
      Top             =   90
      Width           =   11385
      _Version        =   65536
      _ExtentX        =   20082
      _ExtentY        =   11033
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
      Begin VB.Frame Frame1 
         Height          =   1740
         Left            =   8220
         TabIndex        =   23
         Top             =   2490
         Width           =   2600
         Begin VB.TextBox TxtTipoMovimento 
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
            Left            =   1900
            MaxLength       =   3
            TabIndex        =   25
            Top             =   150
            Width           =   615
         End
         Begin VB.TextBox TxtBancoFin 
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
            Left            =   1900
            MaxLength       =   10
            TabIndex        =   28
            Top             =   880
            Width           =   615
         End
         Begin VB.Label LblBancoDescricao 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   50
            TabIndex        =   29
            Top             =   1250
            Width           =   2490
         End
         Begin VB.Label LblTipomovimentoDescricao 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   50
            TabIndex        =   26
            Top             =   510
            Width           =   2490
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "&Banco Financeiro : "
            Height          =   210
            Left            =   100
            TabIndex        =   27
            Top             =   880
            Width           =   1395
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "&Tipo de Movimento : "
            Height          =   210
            Left            =   100
            TabIndex        =   24
            Top             =   180
            Width           =   1470
         End
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   800
         Left            =   7770
         Picture         =   "FrmCobDocDvBaixa.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   32
         ToolTipText     =   "Sair"
         Top             =   5280
         Width           =   3500
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   800
         Left            =   150
         Picture         =   "FrmCobDocDvBaixa.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Baixar"
         Top             =   5280
         Width           =   3500
      End
      Begin VB.CommandButton CmdVisualizar 
         Height          =   800
         Left            =   4050
         Picture         =   "FrmCobDocDvBaixa.frx":0EDE
         Style           =   1  'Graphical
         TabIndex        =   31
         ToolTipText     =   "Relatório"
         Top             =   5280
         Width           =   3500
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4245
         Left            =   630
         TabIndex        =   1
         Top             =   780
         Width           =   4365
         _Version        =   65536
         _ExtentX        =   7699
         _ExtentY        =   7488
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
         Begin VB.TextBox TxtLiberacao 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2565
            MaxLength       =   10
            TabIndex        =   22
            Top             =   3810
            Width           =   1600
         End
         Begin VB.TextBox TxtCobrador 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1080
            MaxLength       =   6
            TabIndex        =   3
            Top             =   180
            Width           =   345
         End
         Begin VB.TextBox TxtJuros 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2565
            TabIndex        =   20
            Top             =   3480
            Width           =   1600
         End
         Begin VB.TextBox TxtFicha 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3135
            MaxLength       =   6
            TabIndex        =   6
            Top             =   630
            Width           =   1005
         End
         Begin Threed.SSCommand CmdCalcJuros 
            Height          =   300
            Left            =   1950
            TabIndex        =   18
            ToolTipText     =   "Calcular Juros"
            Top             =   3480
            Width           =   255
            _Version        =   65536
            _ExtentX        =   450
            _ExtentY        =   529
            _StockProps     =   78
            ForeColor       =   255
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   1
            Picture         =   "FrmCobDocDvBaixa.frx":11E8
         End
         Begin Threed.SSCommand CmdVisualizarCalcJuros 
            Height          =   300
            Left            =   2250
            TabIndex        =   19
            ToolTipText     =   "Visualizar Demonstrativo do Juros"
            Top             =   3480
            Width           =   255
            _Version        =   65536
            _ExtentX        =   450
            _ExtentY        =   529
            _StockProps     =   78
            ForeColor       =   255
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   1
            Picture         =   "FrmCobDocDvBaixa.frx":1782
         End
         Begin VB.Label LblValorBase 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFC0C0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Valor"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2565
            TabIndex        =   39
            Top             =   3090
            Width           =   1605
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Base de Calculo :"
            ForeColor       =   &H00C00000&
            Height          =   210
            Left            =   150
            TabIndex        =   38
            Top             =   3090
            Width           =   1260
         End
         Begin VB.Label LblEmissaoRc 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Emissao"
            Height          =   255
            Left            =   2565
            TabIndex        =   37
            Top             =   2790
            Width           =   1605
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Emissão do Ultimo RC:"
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   150
            TabIndex        =   36
            Top             =   2790
            Width           =   1590
         End
         Begin VB.Label LblValorRc 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Valor"
            Height          =   255
            Left            =   2565
            TabIndex        =   35
            Top             =   2460
            Width           =   1605
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Valor dos  RCs :"
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   150
            TabIndex        =   34
            Top             =   2460
            Width           =   1185
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&Liberação :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   150
            TabIndex        =   21
            Top             =   3810
            Width           =   975
         End
         Begin VB.Label LblCobradorDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1500
            TabIndex        =   4
            Top             =   180
            Width           =   2655
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "&Cobrador :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   2
            Top             =   210
            Width           =   900
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Vencimento :"
            Height          =   195
            Left            =   150
            TabIndex        =   15
            Top             =   2145
            Width           =   930
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Emissão :"
            Height          =   195
            Left            =   150
            TabIndex        =   13
            Top             =   1845
            Width           =   675
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Valor :"
            Height          =   195
            Left            =   150
            TabIndex        =   11
            Top             =   1545
            Width           =   450
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Documento :"
            Height          =   195
            Left            =   150
            TabIndex        =   8
            Top             =   1245
            Width           =   915
         End
         Begin VB.Label LblDocumento 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Documento"
            Height          =   255
            Left            =   2565
            TabIndex        =   10
            Top             =   1245
            Width           =   1605
         End
         Begin VB.Label LblEspecie 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Especie"
            Height          =   255
            Left            =   1860
            TabIndex        =   9
            Top             =   1245
            Width           =   555
         End
         Begin VB.Label LblVencimento 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Vencimento"
            Height          =   255
            Left            =   2565
            TabIndex        =   16
            Top             =   2145
            Width           =   1605
         End
         Begin VB.Label LblEmissao 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Emissao"
            Height          =   255
            Left            =   2565
            TabIndex        =   14
            Top             =   1845
            Width           =   1605
         End
         Begin VB.Label LblValor 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Valor"
            Height          =   255
            Left            =   2565
            TabIndex        =   12
            Top             =   1545
            Width           =   1605
         End
         Begin VB.Label LblNome 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Nome"
            Height          =   255
            Left            =   150
            TabIndex        =   7
            Top             =   945
            Width           =   4005
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "&Juros :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   150
            TabIndex        =   17
            Top             =   3480
            Width           =   585
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Ficha :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   5
            Top             =   660
            Width           =   600
         End
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "DV"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   72
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   1650
         Left            =   5310
         TabIndex        =   40
         Top             =   1710
         Width           =   1995
      End
      Begin VB.Label LblDataBase 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "DATA BASE : 01/01/2001"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3285
         TabIndex        =   33
         Top             =   300
         Width           =   3765
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1800
         Left            =   8280
         Picture         =   "FrmCobDocDvBaixa.frx":18DC
         Stretch         =   -1  'True
         Top             =   570
         Width           =   2550
      End
   End
   Begin Crystal.CrystalReport Imprimir 
      Left            =   0
      Top             =   0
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
End
Attribute VB_Name = "FrmCobDocDvBaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Registro As String
Private Sub Form_Load()
    ServerOk = "OK"
    On Error Resume Next
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    LimpaCampos
    Me.Show
    If EmpresaFixa <> "00" Then
        MsgBox "Somente Matriz poderá fazer AS baixas ...", vbExclamation, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
   'Ajuste
    TxtCobrador.SetFocus
    '**********************************************************************************
    Call Vinculo_Log(Me, "R", , TblWorkEmp("Empresa"))
    DescricaoTipomovimento
    DescricaoBancoFin
    '**********************************************************************************
End Sub
Private Sub LimpaCampos()
    TxtFicha = ""
    TxtJuros = ""
    TxtLiberacao = ""
    LblEspecie = ""
    LblDocumento = ""
    LblValor = ""
    LblEmissao = ""
    LblVencimento = ""
    LblNome = ""
    LblValorRc = ""
    LblEmissaoRc = ""
    LblValorBase = ""
End Sub
Private Sub TxtCobrador_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCobrador.SelStart = 0
    TxtCobrador.SelLength = Len(TxtCobrador)
    TxtCobrador.BackColor = &H80000016
End Sub
Private Sub TxtCobrador_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCobrador = ""
        FocoPoint = True
        Set Foco = FrmCobDoc.TxtCobrador
        FrmGridCobCobrador.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCobrador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        LimpaCampos
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCobrador_LostFocus()
    TxtCobrador.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCobrador) <> 0 Then
        MascTip = "##": MascCpo = TxtCobrador: Mascara: TxtCobrador = MascRet
        DescricaoCobrador
    End If
End Sub
Private Sub DescricaoCobrador()
    On Error Resume Next
    SQL = "SELECT * FROM CobCobrador WHERE Codigo = " + AspTip + TxtCobrador + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCobradorDescricao.Caption = TblCons("Nome")
    Else
        LblCobradorDescricao.Caption = ""
        If TxtCobrador <> "" Then
            MsgBox "Cobrador Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCobrador.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtFicha_GotFocus()
    TxtFicha.SelStart = 0
    TxtFicha.SelLength = Len(TxtFicha)
End Sub
Private Sub TxtFicha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFicha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        TxtFicha = ""
        TxtCobrador.SetFocus
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFicha_LostFocus()
    TxtFicha.BackColor = &H80000005
    If Len(TxtFicha) <> 0 Then
        MascTip = "######": MascCpo = TxtFicha: Mascara: TxtFicha = MascRet
        DescricaoFicha
    End If
End Sub
Private Sub DescricaoFicha()
    SQL = "SELECT * FROM  CobDocCobr "
    SQL = SQL + " WHERE Ficha = " + AspTip + TxtFicha + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Ficha Não Cadastrada ... ", vbExclamation, "Atenção !!!"
        TxtFicha.SetFocus
        Set TblCons = Nothing
    Else
        SQL = "SELECT * FROM  CobDoc "
        SQL = SQL + " WHERE Registro = " + AspTip + TblCons("Registro") + AspTip
        Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
        If TblConsDoc("Cobrador") <> TxtCobrador Then
            MsgBox "Ficha NÃO pertence ao cobrador ... ", vbExclamation, "Atenção !!!"
            TxtFicha.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
        If TblConsDoc("Especie") <> "DV" Then
            MsgBox "Ficha NÃO é um documento DV  ... ", vbExclamation, "Atenção !!!"
            TxtFicha.SetFocus
            Set TblCons = Nothing
            LimpaCampos
            TxtFicha.SetFocus
            Exit Sub
        End If
        Registro = TblCons("Registro")
        If Not (IsNull(TblCons("Juros"))) Then
            MascTip = "99999999#,##": MascCpo = TblCons("Juros"): Mascara
            TxtJuros = MascRet
        Else
            TxtJuros = "0"
        End If
        LblEspecie = TblConsDoc("Especie")
        LblDocumento = TblConsDoc("Documento")
        MascTip = "99999999#,##": MascCpo = TblConsDoc("Valor"): Mascara
        LblValor = MascRet
        MascTip = "##/##/####": MascCpo = TblConsDoc("Emissao"): Mascara
        LblEmissao = MascRet
        If Not (IsNull(TblConsDoc("Liberacao"))) Then
            MascTip = "##/##/####": MascCpo = TblConsDoc("Liberacao"): Mascara
        Else
            MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
        End If
        TxtLiberacao = MascRet
        MascTip = "##/##/####": MascCpo = TblConsDoc("Vencimento"): Mascara
        LblVencimento = MascRet
        '**********************************************************************************
        SQL = "SELECT MAX(Emissao) AS Emissao, SUM(ABS(Valor)) AS Valor FROM  CobDoc "
        SQL = SQL + " WHERE Ficha = " + MSqlStr(TblConsDoc("Ficha"))
        SQL = SQL + " AND Especie = " + MSqlStr(UCase("RC"))
        Set TblConsDocRc = AbreTabela.SqlSELECT(SQL)
        LblValorRc = MFormat(TblConsDocRc("Valor"), "99999999#,##")
        LblEmissaoRc = MFormat(TblConsDocRc("Emissao"), "##/##/####")
        Set TblConsDocRc = Nothing
        '**********************************************************************************
        LblValorBase = MFormat(MVal(LblValor) - MVal(LblValorRc), "99999999#,##")
        '**********************************************************************************
        SQL = "SELECT Nome FROM  CadCliente "
        SQL = SQL + " WHERE Cartao = " + AspTip + TblConsDoc("Cartao") + AspTip
        Set TblConsCli = AbreTabela.SqlSELECT(SQL)
        LblNome = TblConsCli("Nome")
        If Not (IsNull(TblConsDoc("Pagamento"))) Then
            Msg = MsgBox("Ficha já Baixada ... " + Chr(13) + Chr(13) + "Deseja alterar ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbNo Then
                Set TblConsDoc = Nothing
                Set TblConsCli = Nothing
                Set TblCons = Nothing
                LimpaCampos
                TxtFicha.SetFocus
                Exit Sub
            Else
                TxtJuros.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
    Set TblConsDoc = Nothing
    Set TblConsCli = Nothing
    Set TblCons = Nothing
End Sub
Private Sub TxtJuros_GotFocus()
    TxtJuros.SelStart = 0
    TxtJuros.SelLength = Len(TxtJuros)
    TxtJuros.BackColor = &H80000016
End Sub
Private Sub TxtJuros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtJuros_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        LimpaCampos
        TxtFicha.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(",") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtJuros_LostFocus()
    TxtJuros.BackColor = &H80000005
    If Len(TxtJuros) <> 0 Then
        MascTip = "9999999#,##": MascCpo = TxtJuros: Mascara: TxtJuros = MascRet
    End If
End Sub
Private Sub TxtLiberacao_GotFocus()
    If TxtLiberacao = "" Or Val(TxtLiberacao) = 0 Then
        TxtLiberacao = CStr(TblWorkEmp("Data"))
    End If
    TxtLiberacao.SelStart = 0
    TxtLiberacao.SelLength = Len(TxtLiberacao)
    TxtLiberacao.BackColor = &H80000016
End Sub
Private Sub TxtLiberacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLiberacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        LimpaCampos
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLiberacao_LostFocus()
    If TxtLiberacao = "" Then Exit Sub
    On Error GoTo 1000
    TxtLiberacao.BackColor = &H80000005
    If Len(TxtLiberacao) <> 0 Then
        Set Foco = Me.TxtLiberacao
        MascMsg = "NÃO": MascTip = "##/##/####": MascCpo = TxtLiberacao: Mascara: TxtLiberacao = MascRet
    End If
    If CDate(TxtLiberacao) < CDate(TblWorkEmp("Data")) Then
        MsgBox "Data Liberação  Invalida ... ", vbExclamation, "Atenção !!!"
        TxtLiberacao.SetFocus
        Exit Sub
    End If
    Exit Sub
1000
    MsgBox "Data Liberação  Invalida ... ", vbExclamation, "Atenção !!!"
    TxtLiberacao = ""
    TxtLiberacao.SetFocus
    Exit Sub
End Sub
Private Sub CmdCalcJuros_Click()
    Call CalcularJurosDV(Me, Registro)
End Sub
Private Sub CmdVisualizarCalcJuros_Click()
    If Registro = "" Then Exit Sub
    FrmReadMe.Show
End Sub
Private Sub CmdTaxa_Click()
    TxtRecebimentovalor = MVal(TxtValor) + MVal(TxtJuros) + MVal(TxtRecebimentoTaxa)
    MascTip = "999999999999#,##": MascCpo = TxtRecebimentovalor: Mascara: TxtRecebimentovalor = MascRet
End Sub
Private Sub CmdVisualizar_Click()
    If TxtCobrador = "" Then TxtCobrador.SetFocus: Exit Sub
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CobDocRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CobDocRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Especie = 'DV'" + Chr(13)
    SQL = SQL + " AND   Pagamento = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " AND   Cobrador = " + MSqlStr(TxtCobrador)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CobDocDvBaixa.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório de Documentos Baixados por Ficha"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        LimpaCampos
        TxtFicha.SetFocus
        Exit Sub
    End If
End Sub
Private Sub CmdImpOK_Click()
    If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: Exit Sub
    If TxtBancoFin = "" Then TxtBancoFin.SetFocus: Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "UPDATE CobDocCobr SET " + Chr(13)
    MascTip = "999999999#.##": MascCpo = TxtJuros: Mascara
    SQL = SQL + " Juros = " + AspTip + MascRet + AspTip + " , " + Chr(13)
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " Recebimento =" + MascRetSql + " , " + Chr(13)
    MascTip = "999999999#.##": MascCpo = MVal(TxtJuros) + MVal(LblValor): Mascara
    SQL = SQL + " RecebimentoValor =" + AspTip + MascRet + AspTip + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE CobDocCobr SET " + Chr(13)
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + " ScpcBaixa =" + MascRetSql + "  " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND ScpcCidade IS NOT NULL "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE CobDoc SET "
    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
    SQL = SQL + "Pagamento = " + MascRetSql + " , "
    MascTip = "##/##/####": MascCpo = TxtLiberacao: Mascara
    SQL = SQL + "Liberacao = " + MascRetSql
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(CDate(Date)): Mascara
    SQL = SQL + " , Alterado = " + MascRetSql
    SQL = SQL + "WHERE Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE CobDoc SET " + Chr(13)
    SQL = SQL + " BaixaOk = " + MSqlStr("X") + "," + Chr(13)
    SQL = SQL + " TipoMovimento = " + MSqlStr(TxtTipoMovimento) + "," + Chr(13)
    SQL = SQL + " BancoFin = " + MSqlStr(TxtBancoFin) + Chr(13) + "," + Chr(13)
    SQL = SQL + " Deposito = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " WHERE Registro =" + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT ScpcEnvioOK FROM  CobDocCobr "
    SQL = SQL + "WHERE Registro = " + MSqlStr(Registro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons("ScpcEnvioOK")) Then
        If TblCons("ScpcEnvioOK") = "X" Then
            SQL = "UPDATE CobDocCobr SET " + Chr(13)
            MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
            SQL = SQL + " ScpcBaixa = " + MascRetSql + " ," + Chr(13)
            SQL = SQL + " ScpcBaixaOK = " + MSqlStr("X") + " ," + Chr(13)
            SQL = SQL + " ScpcBaixaReg = " + AspTip + Left(UsuarioOracle, 10) + AspTip + "  " + Chr(13)
            SQL = SQL + " WHERE  " + Chr(13)
            SQL = SQL + " Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '*********************** WRITE *****************************************************
    Ms = "TipoMovimento=" + TxtTipoMovimento + ","
    Ms = Ms + "BancoFin=" + TxtBancoFin
    Call Vinculo_Log(Me, "W", Ms, TblWorkEmp("Empresa"))
    '**********************************************************************************
    LimpaCampos
    TxtFicha.SetFocus
End Sub
Private Sub TxtTipomovimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipomovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipomovimento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipomovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DescricaoTipomovimento
    End If
End Sub
Private Sub DescricaoTipomovimento()
    If TxtTipoMovimento = "" Then Exit Sub
    If TxtTipoMovimento = "000" Then
        Me.Hide
        MsgBox "Tipo NÃO permitido para o Financeiro", vbExclamation, "Atenção !!!"
        Me.Show: DoEvents
        TxtTipoMovimento.SetFocus
        Exit Sub
    End If
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblConsTm = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTm.EOF) Then
        LblTipomovimentoDescricao.Caption = TblConsTm("Nome")
    Else
        LblTipomovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            Me.Hide
            MsgBox "TipoMovimento NÃO Cadastrado", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtTipoMovimento = ""
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblConsTm = Nothing
End Sub
Private Sub TxtBancoFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtBancoFin.SelStart = 0
    TxtBancoFin.SelLength = Len(TxtBancoFin)
    TxtBancoFin.BackColor = &H80000016
End Sub
Private Sub TxtBancoFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtBancoFin = ""
        FocoPoint = True
        Set Foco = Me.TxtBancoFin
        FrmGridCadBanco.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBancoFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBancoFin_LostFocus()
    TxtBancoFin.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBancoFin) <> 0 Then
        MascTip = "###": MascCpo = TxtBancoFin: Mascara: TxtBancoFin = MascRet
        DescricaoBancoFin
    End If
End Sub
Private Sub DescricaoBancoFin()
    SQL = "SELECT * FROM CadBanco WHERE Codigo = " + MSqlStr(TxtBancoFin) + Chr(13)
    SQL = SQL + Vinculo_GrupoEmpresa("AND", "Empresa", "Financeiro", TblWorkEmp("Empresa"))
    
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
            LblBancoDescricao.Caption = TblCons("Nome")
    Else
            LblBancoDescricao.Caption = ""
            If TxtBancoFin <> "" Then
                 MsgBox "  BANCO NÃO CADASTRADO OU" + Chr(13) + "NÃO PERTENCE A ESTA EMPRESA", vbExclamation, "Atenção !!!"
                 TxtBancoFin.SetFocus
            End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Ajuste()
    Me.Show
    SQL = "SELECT ficha,Liberacao FROM CobDocMDB WHERE LIBERACAO IS not NULL ORDER BY FICHA"
    AbreTabela.SqlSELECT (SQL)
    Set TblMDB = AbreTabela.SqlSELECT(SQL)
    TblMDB.MoveFirst
    While Not (TblMDB.EOF)
        SQL = "SELECT REGISTRO  FROM CobDocCOBR  WHERE FICHA = " + AspTip + TblMDB("FICHA") + AspTip
        AbreTabela.SqlSELECT (SQL)
        Set TblDOCCOBR = AbreTabela.SqlSELECT(SQL)
        If Not (TblDOCCOBR.EOF) Then
            SQL = "UPDATE CobDoc SET "
            MascTip = "##/##/####": MascCpo = TblMDB("Liberacao"): Mascara
            SQL = SQL + "Liberacao = " + MascRetSql
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(CDate(Date)): Mascara
            SQL = SQL + " , Alterado = " + MascRetSql
            SQL = SQL + " WHERE Registro = " + AspTip + TblDOCCOBR("Registro") + AspTip
            AbreTabela.SqlSELECT (SQL)
        End If
        Me.Caption = TblMDB("FICHA")
        TblMDB.MoveNext
    Wend
    Close
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
