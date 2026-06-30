VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCartDocumentoBaixaValorEspecie 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Baixa por Valor e Especie"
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
   Icon            =   "FrmCartDocumentoBaixaValorEspecie.frx":0000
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
      Begin VB.Frame Frame1 
         Height          =   1600
         Left            =   6720
         TabIndex        =   19
         Top             =   1815
         Width           =   4545
         Begin VB.TextBox TxtLocal 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3975
            MaxLength       =   2
            TabIndex        =   21
            Top             =   210
            Width           =   480
         End
         Begin VB.TextBox TxtTipoRecebimento 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3975
            MaxLength       =   4
            TabIndex        =   24
            Top             =   855
            Width           =   480
         End
         Begin VB.Label LblLocal 
            AutoSize        =   -1  'True
            Caption         =   "&Local :"
            Height          =   210
            Left            =   120
            TabIndex        =   20
            Top             =   210
            Width           =   480
         End
         Begin VB.Label LblLocalDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   120
            TabIndex        =   22
            Top             =   525
            Width           =   4305
         End
         Begin VB.Label LblTipoRecebimentoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   120
            TabIndex        =   25
            Top             =   1170
            Width           =   4305
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "&Tipo de Recebimento :"
            Height          =   210
            Left            =   120
            TabIndex        =   23
            Top             =   855
            Width           =   1590
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "JUROS E/OU DESCONTOS"
         Height          =   585
         Left            =   150
         TabIndex        =   35
         Top             =   3360
         Width           =   11100
         Begin VB.CheckBox ChkJurDesc 
            Caption         =   "USAR PARAMETROS DE JUROS E DESCONTOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   315
            Left            =   2115
            TabIndex        =   36
            Top             =   180
            Value           =   1  'Checked
            Width           =   7695
         End
      End
      Begin VB.ListBox ListaEspecieSelecionado 
         BackColor       =   &H00E3FDFB&
         Height          =   1320
         Left            =   3480
         Sorted          =   -1  'True
         TabIndex        =   18
         Top             =   2050
         Width           =   3000
      End
      Begin VB.ListBox ListaEspecie 
         BackColor       =   &H00E3FDFB&
         Height          =   1320
         Left            =   150
         Sorted          =   -1  'True
         TabIndex        =   16
         Top             =   2050
         Width           =   3000
      End
      Begin VB.CommandButton CmdVisualizar 
         Height          =   800
         Left            =   3930
         Picture         =   "FrmCartDocumentoBaixaValorEspecie.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Visualizar"
         Top             =   5000
         Width           =   3500
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   800
         Left            =   7750
         Picture         =   "FrmCartDocumentoBaixaValorEspecie.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   34
         ToolTipText     =   "Sair"
         Top             =   5000
         Width           =   3500
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   800
         Left            =   150
         Picture         =   "FrmCartDocumentoBaixaValorEspecie.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   32
         ToolTipText     =   "Baixar"
         Top             =   5000
         Width           =   3500
      End
      Begin Threed.SSFrame FraCod 
         Height          =   645
         Left            =   150
         TabIndex        =   6
         Top             =   1200
         Width           =   11100
         _Version        =   65536
         _ExtentX        =   19579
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
         Begin VB.TextBox TxtVenMin 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0FF&
            ForeColor       =   &H000000C0&
            Height          =   315
            Left            =   7770
            MaxLength       =   10
            TabIndex        =   12
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1110
            MaxLength       =   10
            TabIndex        =   8
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   10
            Top             =   200
            Width           =   1400
         End
         Begin VB.TextBox TxtVenMax 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0FF&
            ForeColor       =   &H000000C0&
            Height          =   315
            Left            =   9600
            MaxLength       =   10
            TabIndex        =   14
            Top             =   200
            Width           =   1400
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "VENCIMENTO :"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   6600
            TabIndex        =   11
            Top             =   240
            Width           =   1065
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "EMISSÃO :"
            Height          =   210
            Left            =   180
            TabIndex        =   7
            Top             =   240
            Width           =   780
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2595
            TabIndex        =   9
            Top             =   240
            Width           =   120
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   9330
            TabIndex        =   13
            Top             =   240
            Width           =   120
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10830
         Top             =   4830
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
      Begin Threed.SSFrame SSFrame1 
         Height          =   1035
         Left            =   150
         TabIndex        =   1
         Top             =   180
         Width           =   11100
         _Version        =   65536
         _ExtentX        =   19579
         _ExtentY        =   1826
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
         Begin VB.OptionButton ChkVinculo 
            Caption         =   "Vínculo"
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   0
            Left            =   100
            TabIndex        =   40
            Top             =   240
            Value           =   -1  'True
            Width           =   915
         End
         Begin VB.OptionButton ChkVinculo 
            Caption         =   "Destinatário"
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   1
            Left            =   1200
            TabIndex        =   39
            Top             =   240
            Width           =   1245
         End
         Begin VB.TextBox TxtObservacao 
            Height          =   315
            Left            =   1200
            MaxLength       =   50
            TabIndex        =   5
            Top             =   600
            Width           =   9705
         End
         Begin VB.TextBox TxtVinculo 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2970
            MaxLength       =   7
            TabIndex        =   2
            Top             =   240
            Width           =   1010
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "&Observação:"
            Height          =   210
            Left            =   100
            TabIndex        =   4
            Top             =   600
            Width           =   945
         End
         Begin VB.Label LblVinculoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3990
            TabIndex        =   3
            Top             =   240
            Width           =   6945
         End
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   825
         Left            =   150
         TabIndex        =   26
         Top             =   3930
         Width           =   11100
         _Version        =   65536
         _ExtentX        =   19579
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
         Begin VB.TextBox TxtValorPago 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   9345
            MaxLength       =   20
            TabIndex        =   31
            Top             =   390
            Width           =   1650
         End
         Begin VB.Label Label12 
            Caption         =   "Qtd                    Saldo                     Saldo Corrigido"
            Height          =   195
            Left            =   2400
            TabIndex        =   38
            Top             =   180
            Width           =   3885
         End
         Begin VB.Label LblSaldoPagar 
            Alignment       =   2  'Center
            BackColor       =   &H00FFC0C0&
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
            Height          =   315
            Left            =   4560
            TabIndex        =   37
            Top             =   390
            Width           =   1650
         End
         Begin VB.Label LblSaldoQtd 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFC0&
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
            Height          =   315
            Left            =   2100
            TabIndex        =   28
            Top             =   390
            Width           =   810
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "&VALOR A SER BAIXADO  :"
            Height          =   210
            Left            =   7320
            TabIndex        =   30
            Top             =   390
            Width           =   1950
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "&VALOR ABERTO FILTRO :"
            Height          =   210
            Left            =   180
            TabIndex        =   27
            Top             =   390
            Width           =   1890
         End
         Begin VB.Label LblSaldo 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFC0&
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
            Height          =   315
            Left            =   2910
            TabIndex        =   29
            Top             =   390
            Width           =   1650
         End
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "SELECIONADAS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   225
         Left            =   3480
         TabIndex        =   17
         Top             =   1850
         Width           =   3000
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "ESPECIE/TIPO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   225
         Left            =   150
         TabIndex        =   15
         Top             =   1850
         Width           =   3000
      End
   End
End
Attribute VB_Name = "FrmCartDocumentoBaixaValorEspecie"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SqlWhere As String
Dim SQLOrdem As String
Dim Codigo As String
Dim Lista As String
Dim Opcao As Integer
Dim BaixaMaior As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6345
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    TxtVinculo.SetFocus
End Sub
Private Sub ChkVinculo_Click(Index As Integer)
    TxtVinculo.SetFocus
End Sub
Private Sub TxtVinculo_Click()
    TxtEmiMin = ""
    TxtEmiMax = ""
    TxtVenMin = ""
    TxtVenMax = ""
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    TxtLocal = ""
    LblLocalDescricao = ""
    TxtTipoRecebimento = ""
    LblTipoRecebimentoDescricao = ""
    LblSaldoQtd = ""
    LblSaldo = ""
    LblSaldoPagar = ""
    TxtValorPago = ""
End Sub
Private Sub TxtVinculo_GotFocus()
    If TxtVinculo = "" And TxtCodigo = "" Then
        TxtVinculo = TxtCodigo
    End If
    MensStatusBar "[F1]-Grid"
    TxtVinculo.SelStart = 0
    TxtVinculo.SelLength = Len(TxtVinculo)
    TxtVinculo.BackColor = &H80000016
End Sub
Private Sub TxtVinculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtVinculo = ""
        FocoPoint = True
        Set Foco = Me.TxtVinculo
        FrmGridCadDestinatario.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": ListaAssociadoOk = False
    If KeyCode = vbKeyDown Then SendKeys "{TAB}": ListaAssociadoOk = False
End Sub
Private Sub TxtVinculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If MVal(TxtVinculo) = 0 Then
            TxtVinculo = ""
            LblVinculoDescricao = ""
            CmdImpCancel.SetFocus
        Else
            SendKeys "{TAB}"
        End If
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtVinculo_LostFocus()
    MensStatusBar ""
    If Len(TxtVinculo) <> 0 Then
        MascTip = "#####": MascCpo = Left(TxtVinculo, 5): Mascara: TxtVinculo = MascRet
        CalcDacVinculo
        ListaAssociadoOk = False
    End If
    DescricaoVinculo
    TxtVinculo.BackColor = &H80000005
End Sub
Private Sub DescricaoVinculo()
    SQL = "SELECT * FROM CadDestinatario WHERE Codigo = " + MSqlStr(TxtVinculo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If IsNull(TblCons("Nome")) Then
            Nome = TblCons("NomeFat")
        Else
            Nome = TblCons("Nome")
        End If
        LblVinculoDescricao.Caption = Nome
        CarregaEspecie
        If ListaEspecie.ListCount = 0 Then
            MsgBox "Não há Documentos para este Vínculo", vbExclamation, "Atenção !!!"
            TxtVinculo.SetFocus
            Exit Sub
        End If
        CarregaEmissao
        CarregaVencimento
        CarregaSaldo
    Else
        LblVinculoDescricao.Caption = ""
        If TxtVinculo <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtVinculo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then ListaEspecie.ListIndex = 0: ListaEspecie.SetFocus
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: ListaEspecie.ListIndex = 0: ListaEspecie.SetFocus
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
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
        LblLocalDescricao.Caption = TblCons("Nome")
        TxtTipoRecebimento = TblCons("TipoRecebimento")
        DescricaoTipoRecebimento
    Else
        LblLocalDescricao.Caption = ""
        If TxtLocal <> "" Then
            MsgBox "LOCAL NÃO CADASTRADO OU VINCULADO A EMPRESA", vbExclamation, "Atenção !!!"
            TxtLocal = "00"
            LblLocalDescricao.Caption = "NÃO DEFINIDO"
            TxtLocal.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoRecebimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoRecebimento.SelStart = 0
    TxtTipoRecebimento.SelLength = Len(TxtTipoRecebimento)
    TxtTipoRecebimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoRecebimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoRecebimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoRecebimento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then: TxtValorPago.SetFocus: Exit Sub
End Sub
Private Sub TxtTipoRecebimento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtValorPago.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoRecebimento_LostFocus()
    TxtTipoRecebimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoRecebimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoRecebimento: Mascara: TxtTipoRecebimento = MascRet
        DescricaoTipoRecebimento
    End If
End Sub
Private Sub DescricaoTipoRecebimento()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoRecebimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoRecebimentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoRecebimentoDescricao.Caption = ""
        If TxtTipoRecebimento <> "" Then
            MsgBox "TIPO DE RECEBIMENTO NÃO CADASTRADO", vbExclamation, "Atenção !!!"
            TxtTipoRecebimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub CalcDacVinculo()
    If Val(TxtVinculo) = 0 Then TxtVinculo = "": Exit Sub
    Calcular = 0: WZA = Left(TxtVinculo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtVinculo = Left(TxtVinculo, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub CarregaEspecie()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    '****************************************************************************************************************************
    If TxtVinculo = "" Then GoTo 100
    '****************************************************************************************************************************
    SQL = "SELECT Especie FROM CartDocumento " + Chr(13)
    If ChkVinculo(0).Value = True Then
       SQL = SQL + " WHERE Devedor " + Vinculo_Codigo(TxtVinculo, "CadDestinatario") + Chr(13)
    Else
       SQL = SQL + " WHERE Devedor = " + MSqlStr(TxtVinculo) + Chr(13)
    End If
    SQL = SQL + " AND   Pagamento IS NULL" + Chr(13)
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
    Screen.MousePointer = 0
End Sub
Private Sub ListaEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Lista = ListaEspecie
        If Lista = "" Then Exit Sub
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
        CarregaSaldo
        If ListaEspecie.ListCount <> 0 Then
           ListaEspecie.SetFocus
        Else
           TxtLocal.SetFocus
        End If
    End If
End Sub
Private Sub ListaEspecie_DblClick()
    Lista = ListaEspecie
    If Lista = "" Then Exit Sub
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
    CarregaSaldo
    If ListaEspecie.ListCount <> 0 Then
       ListaEspecie.SetFocus
    Else
       TxtLocal.SetFocus
    End If
End Sub
Private Sub ListaEspecieSelecionado_DblClick()
    Lista = ListaEspecieSelecionado
    If Lista = "" Then Exit Sub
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
    CarregaSaldo
    ListaEspecieSelecionado.SetFocus
End Sub
Private Sub CarregaEmissao()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Min(Emissao),Max(Emissao) FROM CartDocumento " + Chr(13)
    If ChkVinculo(0).Value = True Then
       SQL = SQL + " WHERE Devedor " + Vinculo_Codigo(TxtVinculo, "CadDestinatario") + Chr(13)
    Else
       SQL = SQL + " WHERE Devedor = " + MSqlStr(TxtVinculo) + Chr(13)
    End If
    SQL = SQL + " AND   Pagamento IS NULL" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TxtEmiMin = Format(TblCons(0), "DD/MM/YYYY")
    TxtEmiMax = Format(TblCons(1), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaVencimento()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Min(Vencimento),Max(Vencimento) FROM CartDocumento " + Chr(13)
    If ChkVinculo(0).Value = True Then
       SQL = SQL + " WHERE Devedor " + Vinculo_Codigo(TxtVinculo, "CadDestinatario") + Chr(13)
    Else
       SQL = SQL + " WHERE Devedor = " + MSqlStr(TxtVinculo) + Chr(13)
    End If
    SQL = SQL + " AND   Pagamento IS NULL" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TxtVenMin = Format(TblCons(0), "DD/MM/YYYY")
    TxtVenMax = Format(TblCons(1), "DD/MM/YYYY")
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CarregaSaldo()
    If TxtEmiMin = "" Then Exit Sub
    If TxtEmiMax = "" Then Exit Sub
    If TxtVenMax = "" Then Exit Sub
    If ListaEspecieSelecionado.ListCount = 0 Then Exit Sub
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT C.Vencimento,C.Especie,C.Valor,C.Empresa,C.Local FROM CartDocumento C, CadDestinatario D" + Chr(13)
    SQL = SQL + " WHERE D.Codigo = C.Devedor " + Chr(13)
    If ChkVinculo(0).Value = True Then
       SQL = SQL + " AND   C.Devedor " + Vinculo_Codigo(TxtVinculo, "CadDestinatario") + Chr(13)
    Else
       SQL = SQL + " AND   C.Devedor = " + MSqlStr(TxtVinculo) + Chr(13)
    End If
    SQL = SQL + " AND   C.Pagamento IS NULL" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEspecieSelecionado, 2, "L", False, "C.Especie") + Chr(13)
    SQL = SQL + " AND   C.Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax)
    SQL = SQL + " AND   C.Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax)
    Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
    Qtd = 0: AcLocal = False
    Saldo# = 0
    SaldoPagar# = 0
    While Not (TblConsDoc.EOF)
        If ChkJurDesc.Value = 1 Then
            ValorPagar = CalcularJurDesc(TblConsDoc("Valor"), TblConsDoc("Vencimento"), TblWorkEmp("Data"), TblConsDoc("Especie"))
        Else
            ValorPagar = TblConsDoc("Valor")
        End If
        Saldo# = Saldo# + TblConsDoc("Valor")
        SaldoPagar# = SaldoPagar# + ValorPagar
        Qtd = Qtd + 1
        '******************************** LOCAL E TIPO DE MOVIMENTO **************************************************************
        If MVal(TxtLocal) = 0 Then
            If AcLocal = False And TblConsDoc("Empresa") = TblWorkEmp("Empresa") Then
                AcLocal = True
                TxtLocal = TblConsDoc("Local")
                DescricaoLocal
            End If
        Else
            AcLocal = True
        End If
        '*************************************************************************************************************************
        TblConsDoc.MoveNext
    Wend
    Set TblConsDoc = Nothing
    MascTip = "99999#": MascCpo = Qtd: Mascara: LblSaldoQtd = MascRet
    MascTip = "9999999#,##": MascCpo = Saldo#: Mascara: LblSaldo = MascRet
    MascTip = "9999999#,##": MascCpo = SaldoPagar#: Mascara: LblSaldoPagar = MascRet
    '****************************************************************************************************************************
    If AcLocal = False Then
        TxtLocal = "00"
        LblLocalDescricao.Caption = "NÃO DEFINIDO"
    End If
    Screen.MousePointer = 0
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        CarregaSaldo
        SendKeys "{TAB}"
        Exit Sub
    End If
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        CarregaSaldo
        SendKeys "{TAB}"
        Exit Sub
    End If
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        CarregaSaldo
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVenMin_LostFocus()
    TxtVenMin.BackColor = &HC0C0FF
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        CarregaSaldo
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVenMax_LostFocus()
    TxtVenMax.BackColor = &HC0C0FF
    If Len(TxtVenMax) <> 0 Then
        Set Foco = Me.TxtVenMax
        MascTip = "##/##/####": MascCpo = TxtVenMax: Mascara: TxtVenMax = MascRet
    End If
End Sub
Private Sub TxtValorPago_GotFocus()
    CarregaSaldo
    TxtValorPago = LblSaldo
    TxtValorPago.SelStart = 0
    TxtValorPago.SelLength = Len(TxtValorPago)
    TxtValorPago.BackColor = &H80000016
End Sub
Private Sub TxtValorPago_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValorPago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       If MVal(TxtValorPago) = 0 Then
          TxtVinculo_Click
          TxtVinculo.SetFocus
          Exit Sub
       Else
          SendKeys "{TAB}"
          Exit Sub
       End If
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorPago_LostFocus()
    BaixaMaior = False
    TxtValorPago.BackColor = &H80000005
    If Len(TxtValorPago) <> 0 Then
        MascTip = "9999999#,##": MascCpo = TxtValorPago: Mascara: TxtValorPago = MascRet
        If MVal(TxtValorPago) > MVal(LblSaldo) Then
            MsgBox "Valor Recebido maior que Valor do Saldo ...", vbExclamation, "Atenção   !!!"
            MascTip = "9999999#,##": MascCpo = MVal(TxtValorPago) - MVal(LblSaldo): Mascara
            MsgSair = MsgBox("Deseja incluir o Documento de crédito no valor de R$ " + MascRet + " ?", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
            If MsgSair = vbYes Then
                BaixaMaior = True
            Else
                TxtValorPago = LblSaldo
                TxtValorPago.SetFocus
            End If
            Exit Sub
        End If
    End If
End Sub
Private Sub ChkJurDesc_Click()
    CarregaSaldo
End Sub
Private Sub CmdVisualizar_Click()
    If ListaEspecieSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Especie ...", vbExclamation, "Atenção   !!!"
        ListaEspecie.SetFocus
        Exit Sub
    End If
    If TxtEmiMin = "" Then
        MsgBox "Selecione emissão inicial ...", vbExclamation, "Atenção   !!!"
        TxtEmiMin.SetFocus
        Exit Sub
    End If
    If TxtEmiMax = "" Then
        MsgBox "Selecione emissão final...", vbExclamation, "Atenção   !!!"
        TxtEmiMax.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) AS Registros FROM CartDocumento , CadDestinatario " + Chr(13)
    SQL = SQL + " WHERE CadDestinatario.Codigo = CartDocumento.Devedor " + Chr(13)
    If ChkVinculo(0).Value = True Then
       SQL = SQL + " AND   CadDestinatario.Codigo " + Vinculo_Codigo(TxtVinculo, "CadDestinatario") + Chr(13)
    Else
       SQL = SQL + " AND   CadDestinatario.Codigo = " + MSqlStr(TxtVinculo) + Chr(13)
    End If
    SQL = SQL + " AND   CartDocumento.Pagamento IS NULL" + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND ("
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + "CartDocumento.Especie = " + MSqlStr(Left(ListaEspecieSelecionado.List(A), 2)) + Chr(13)
    Next A
    SQL = SQL + " ) "
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax)
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Screen.MousePointer = 0
    If TblCons("Registros") = 0 Then
        Screen.MousePointer = 0
        MsgBox "Não existe registros para este filtro  a serem baixado ...", vbExclamation, "Atenção !!!"
        TxtVinculo.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando arquivos..."
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DROP TABLE " + UsuarioOracle + ".CartDocumentoRel"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CartDocumentoRel" + Chr(13)
    SQL = SQL + " NOLOGGING"
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " CartDocumento.Registro," + Chr(13)
    SQL = SQL + " CartDocumento.Empresa," + Chr(13)
    SQL = SQL + " CartDocumento.Especie," + Chr(13)
    SQL = SQL + " CartDocumento.Parcial," + Chr(13)
    SQL = SQL + " CartDocumento.Documento," + Chr(13)
    SQL = SQL + " CartDocumento.Devedor," + Chr(13)
    SQL = SQL + " CartDocumento.Emissao," + Chr(13)
    SQL = SQL + " CartDocumento.Valor," + Chr(13)
    SQL = SQL + " CartDocumento.TipoEntrada," + Chr(13)
    SQL = SQL + " CartDocumento.TipoRecebimento," + Chr(13)
    SQL = SQL + " CartDocumento.Boleto," + Chr(13)
    SQL = SQL + " CartDocumento.LimiteDesconto," + Chr(13)
    SQL = SQL + " CartDocumento.DescontoConcedido," + Chr(13)
    SQL = SQL + " CartDocumento.Vencimento," + Chr(13)
    SQL = SQL + " CartDocumento.Pagamento," + Chr(13)
    SQL = SQL + " CartDocumento.Associado," + Chr(13)
    SQL = SQL + " CartDocumento.Local," + Chr(13)
    SQL = SQL + " CartDocumento.ValorPago," + Chr(13)
    SQL = SQL + " CartDocumento.ValorJuros," + Chr(13)
    SQL = SQL + " CartDocumento.ValorDescontos," + Chr(13)
    SQL = SQL + " CartDocumento.Observacao," + Chr(13)
    SQL = SQL + " CartDocumento.Pedido," + Chr(13)
    SQL = SQL + " CartDocumento.Usuario," + Chr(13)
    SQL = SQL + " CartDocumento.Barra," + Chr(13)
    SQL = SQL + " CartDocumento.BarraLote," + Chr(13)
    SQL = SQL + " CartDocumento.RemessaBanco," + Chr(13)
    SQL = SQL + " CartDocumento.RemessaAgencia," + Chr(13)
    SQL = SQL + " CartDocumento.RemessaConta," + Chr(13)
    SQL = SQL + " CartDocumento.RemessaData," + Chr(13)
    SQL = SQL + " CartDocumento.RetornoData," + Chr(13)
    SQL = SQL + " CartDocumento.NotasQuantidade," + Chr(13)
    SQL = SQL + " CartDocumento.NotasNumeracao," + Chr(13)
    SQL = SQL + " CartDocumento.FinanceiroOk," + Chr(13)
    SQL = SQL + " CartDocumento.RemessaOK " + Chr(13)
    SQL = SQL + " FROM  CartDocumento , CadDestinatario " + Chr(13)
    SQL = SQL + " WHERE CadDestinatario.Codigo = CartDocumento.Devedor " + Chr(13)
    If ChkVinculo(0).Value = True Then
       SQL = SQL + " AND   CadDestinatario.Codigo " + Vinculo_Codigo(TxtVinculo, "CadDestinatario") + Chr(13)
    Else
       SQL = SQL + " AND   CadDestinatario.Codigo = " + MSqlStr(TxtVinculo) + Chr(13)
    End If
    SQL = SQL + " AND  CartDocumento.Pagamento IS NULL" + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND ("
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + "CartDocumento.Especie = " + MSqlStr(Left(ListaEspecieSelecionado.List(A), 2)) + Chr(13)
    Next A
    SQL = SQL + " ) "
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax)
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CartDocumentoBaixaValorEspecie.Rpt"
    Imprimir.WindowTitle = "Relatório de Documentos a serem Baixados por Especie"
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    If ListaEspecieSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Especie ...", vbExclamation, "Atenção   !!!"
        ListaEspecie.SetFocus
        Exit Sub
    End If
    If TxtEmiMin = "" Then
        MsgBox "Selecione emissão inicial ...", vbExclamation, "Atenção   !!!"
        TxtEmiMin.SetFocus
        Exit Sub
    End If
    If TxtEmiMax = "" Then
        MsgBox "Selecione emissão final...", vbExclamation, "Atenção   !!!"
        TxtEmiMax.SetFocus
        Exit Sub
    End If
     '******************************************************************************************************************************
    If TxtLocal = "00" Then
       MsgBox "LOCAL NÃO CADASTRADO OU VINCULADO A EMPRESA", vbExclamation, "Atenção !!!"
       TxtLocal.SetFocus
       Exit Sub
    End If
    '******************************************************************************************************************************
    If TxtTipoRecebimento = "" Then
        MsgBox "TIPO DE RECEBIMENTO NÃO CADASTRADO", vbExclamation, "Atenção !!!"
        TxtTipoRecebimento.SetFocus
        Exit Sub
    End If
    '******************************************************************************************************************************
    If MVal(TxtValorPago) = 0 Then
        MsgBox "SELECIONE O VALOR A SER PAGO", vbExclamation, "Atenção !!!"
        TxtValorPago.SetFocus
        Exit Sub
    End If
    If ChkJurDesc.Value = 0 Then
       Ms = "Confirme a Baixa SEM o Calculo de Juros e Descontos por pagamento antecipado ???"
       Ns = "SEM O CALCULO DE JUROS E DESCONTOS"
    Else
       Ms = "Confirme a Baixa COM o Calculo de Juros e Descontos por pagamento antecipado ???"
       Ns = "COM O CALCULO DE JUROS E DESCONTOS"
    End If
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!   " + Ns)
    If Msg = vbNo Then
        Me.Show
        DoEvents
        CmdImpOK.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) AS Registros FROM CartDocumento , CadDestinatario " + Chr(13)
    SQL = SQL + " WHERE CadDestinatario.Codigo = CartDocumento.Devedor " + Chr(13)
    If ChkVinculo(0).Value = True Then
       SQL = SQL + " AND   CadDestinatario.Codigo " + Vinculo_Codigo(TxtVinculo, "CadDestinatario") + Chr(13)
    Else
       SQL = SQL + " AND   CadDestinatario.Codigo = " + MSqlStr(TxtVinculo) + Chr(13)
    End If
    SQL = SQL + " AND   CartDocumento.Pagamento IS NULL" + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND ("
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + "CartDocumento.Especie = " + MSqlStr(Left(ListaEspecieSelecionado.List(A), 2)) + Chr(13)
    Next A
    SQL = SQL + " ) "
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax)
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Screen.MousePointer = 0
    If TblCons("Registros") = 0 Then
        Screen.MousePointer = 0
        MsgBox "Não existe registros para este filtro  a serem baixado ...", vbExclamation, "Atenção !!!"
        TxtVinculo.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CartDocumento , CadDestinatario " + Chr(13)
    SQL = SQL + " WHERE  CadDestinatario.Codigo = CartDocumento.Devedor " + Chr(13)
    If ChkVinculo(0).Value = True Then
       SQL = SQL + " AND   CadDestinatario.Codigo " + Vinculo_Codigo(TxtVinculo, "CadDestinatario") + Chr(13)
    Else
       SQL = SQL + " AND   CadDestinatario.Codigo = " + MSqlStr(TxtVinculo) + Chr(13)
    End If
    SQL = SQL + " AND CartDocumento.Pagamento IS NULL" + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " AND ("
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + "CartDocumento.Especie = " + MSqlStr(Left(ListaEspecieSelecionado.List(A), 2)) + Chr(13)
    Next A
    SQL = SQL + " ) "
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Emissao BETWEEN  " + MSqlDat(TxtEmiMin) + " AND " + MSqlDat(TxtEmiMax)
    '****************************************************************************************************************************
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Vencimento BETWEEN  " + MSqlDat(TxtVenMin) + " AND " + MSqlDat(TxtVenMax)
    '****************************************************************************************************************************
    SQL = SQL + " ORDER BY Vencimento, Emissao "
    '****************************************************************************************************************************
    Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
    TblConsDoc.MoveFirst
    Saldo = MVal(TxtValorPago)
    Arquivo.BeginTrans
    If BaixaMaior = True Then
        On Error GoTo ErroNull
        NCpo = 0
        '************************************************************************************************************************
        Registro = PSqlRegSeq("CartDocumento")
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblWorkEmp("Empresa"): CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Especie": CpoTxt(NCpo) = "CR": CpoMas(NCpo) = "A2"
        NCpo = NCpo + 1: Cpo(NCpo) = "Parcial": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A2"
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Format(TblWorkEmp("Data"), "DDMMYY") + "-00": CpoMas(NCpo) = "######-##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Devedor": CpoTxt(NCpo) = TxtVinculo: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Emissao": CpoTxt(NCpo) = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): CpoMas(NCpo) = "##/##/####"
        MascTip = "9999999#.##": MascCpo = MVal(TxtValorPago) - MVal(LblSaldo): Mascara
        NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = Trim(MascRet): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TblConsDoc("TipoEntrada"): CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoRecebimento": CpoTxt(NCpo) = TblConsDoc("TipoRecebimento"): CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Boleto": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "LimiteDesconto": CpoTxt(NCpo) = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoConcedido": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Vencimento": CpoTxt(NCpo) = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pagamento": CpoTxt(NCpo) = "": CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = TblConsDoc("Associado"): CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = TblConsDoc("Local"): CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorPago": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorJuros": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorDescontos": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A50"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = "": CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = UsuarioOracle: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "Barra": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A50"
        NCpo = NCpo + 1: Cpo(NCpo) = "BarraLote": CpoTxt(NCpo) = "": CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "RemessaBanco": CpoTxt(NCpo) = "": CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "RemessaAgencia": CpoTxt(NCpo) = "": CpoMas(NCpo) = "#######"
        NCpo = NCpo + 1: Cpo(NCpo) = "RemessaConta": CpoTxt(NCpo) = "": CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "RemessaData": CpoTxt(NCpo) = "": CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "RetornoData": CpoTxt(NCpo) = "": CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "NotasQuantidade": CpoTxt(NCpo) = "": CpoMas(NCpo) = "99#"
        NCpo = NCpo + 1: Cpo(NCpo) = "NotasNumeracao": CpoTxt(NCpo) = "PAGAMENTO A MAIOR-SALDO:" + LblSaldo + " PAGO:" + TxtValorPago: CpoMas(NCpo) = "A256"
        NCpo = NCpo + 1: Cpo(NCpo) = "FinanceiroOk": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "RemessaOK": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
        On Error GoTo 0
        GoSub IncluirDocumento
        Saldo = MVal(LblSaldo)
    End If
    While Not (TblConsDoc.EOF)
        If Saldo > 0 Then
            ValorDocumento = TblConsDoc("Valor")
            If ChkJurDesc.Value = 1 Then
                ValorPago = CalcularJurDesc(TblConsDoc("Valor"), TblConsDoc("Vencimento"), TblWorkEmp("Data"), TblConsDoc("Especie"))
            Else
                ValorPago = ValorDocumento
            End If
            '************************************************************************************************************************
            ValorJuros = 0
            ValorDesconto = 0
            If ValorPago > TblConsDoc("Valor") Then
                ValorJuros = ValorPago - TblConsDoc("Valor")
            Else
                ValorDesconto = TblConsDoc("Valor") - ValorPago
            End If
            '************************************************************************************************************************
            If ValorDocumento <= Saldo Then
                '********************************************************************************************************************
                SQL = "UPDATE CartDocumento SET " + Chr(13)
                SQL = SQL + "Local  = " + MSqlStr(TxtLocal) + " , " + Chr(13)
                SQL = SQL + "TipoRecebimento  = " + MSqlStr(TxtTipoRecebimento) + " , " + Chr(13)
                SQL = SQL + "Observacao  = " + MSqlStr(TxtObservacao) + " , " + Chr(13)
                SQL = SQL + "Pagamento = " + MSqlDat(TblWorkEmp("Data")) + " , " + Chr(13)
                SQL = SQL + "ValorPago = " + MSqlNum(ValorPago) + " , " + Chr(13)
                SQL = SQL + "ValorJuros = " + MSqlNum(ValorJuros) + " , " + Chr(13)
                SQL = SQL + "ValorDescontos = " + MSqlNum(ValorDesconto) + "   " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Registro = " + AspTip + TblConsDoc("Registro") + AspTip
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                Saldo = Saldo - ValorPago
            Else
                SQL = " SELECT Max(Parcial) as Parcial FROM CartDocumento "
                SQL = SQL + " WHERE "
                SQL = SQL + "Empresa = " + AspTip + TblConsDoc("Empresa") + AspTip
                SQL = SQL + "AND "
                SQL = SQL + "Especie = " + AspTip + TblConsDoc("Especie") + AspTip
                SQL = SQL + "AND "
                SQL = SQL + "Documento = " + AspTip + TblConsDoc("Documento") + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If IsNull(TblCons("Parcial")) Then
                    Parcial = 1
                Else
                    Parcial = Val(Trim(TblCons("Parcial"))) + 1
                End If
                MascTip = "##": MascCpo = Parcial: Mascara: Parcial = MascRet
                Set TblCons = Nothing
                '********************************************************************************************************************
                Registro = PSqlRegSeq("CartDocumento")
                '********************************************************************************************************************
                On Error GoTo ErroNull
                NCpo = 0
                NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
                NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblConsDoc("Empresa"): CpoMas(NCpo) = "##"
                NCpo = NCpo + 1: Cpo(NCpo) = "Especie": CpoTxt(NCpo) = TblConsDoc("Especie"): CpoMas(NCpo) = "A2"
                NCpo = NCpo + 1: Cpo(NCpo) = "Parcial": CpoTxt(NCpo) = Parcial: CpoMas(NCpo) = "A2"
                NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = TblConsDoc("Documento"): CpoMas(NCpo) = "######-##"
                NCpo = NCpo + 1: Cpo(NCpo) = "Devedor": CpoTxt(NCpo) = TblConsDoc("Devedor"): CpoMas(NCpo) = "#####-#"
                NCpo = NCpo + 1: Cpo(NCpo) = "Emissao": CpoTxt(NCpo) = TblConsDoc("Emissao"): CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = Saldo: CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "TipoEntrada": CpoTxt(NCpo) = TblConsDoc("TipoEntrada"): CpoMas(NCpo) = "###"
                NCpo = NCpo + 1: Cpo(NCpo) = "TipoRecebimento": CpoTxt(NCpo) = TblConsDoc("TipoRecebimento"): CpoMas(NCpo) = "###"
                NCpo = NCpo + 1: Cpo(NCpo) = "Boleto": CpoTxt(NCpo) = TblConsDoc("Boleto"): CpoMas(NCpo) = "A30"
                NCpo = NCpo + 1: Cpo(NCpo) = "LimiteDesconto": CpoTxt(NCpo) = TblConsDoc("LimiteDesconto"): CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "DescontoConcedido": CpoTxt(NCpo) = TblConsDoc("DescontoConcedido"): CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "Vencimento": CpoTxt(NCpo) = TblConsDoc("Vencimento"): CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "Pagamento": CpoTxt(NCpo) = TblConsDoc("Pagamento"): CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = TblConsDoc("Associado"): CpoMas(NCpo) = "####"
                NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = TblConsDoc("Local"): CpoMas(NCpo) = "##"
                NCpo = NCpo + 1: Cpo(NCpo) = "ValorPago": CpoTxt(NCpo) = TblConsDoc("ValorPago"): CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "ValorJuros": CpoTxt(NCpo) = TblConsDoc("ValorJuros"): CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "ValorDescontos": CpoTxt(NCpo) = TblConsDoc("ValorDescontos"): CpoMas(NCpo) = "999999999999#.##"
                NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TblConsDoc("Observacao"): CpoMas(NCpo) = "A50"
                NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = TblConsDoc("Pedido"): CpoMas(NCpo) = "######"
                NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = TblConsDoc("Usuario"): CpoMas(NCpo) = "A10"
                NCpo = NCpo + 1: Cpo(NCpo) = "Barra": CpoTxt(NCpo) = TblConsDoc("Barra"): CpoMas(NCpo) = "A50"
                NCpo = NCpo + 1: Cpo(NCpo) = "BarraLote": CpoTxt(NCpo) = TblConsDoc("BarraLote"): CpoMas(NCpo) = "######"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaBanco": CpoTxt(NCpo) = TblConsDoc("RemessaBanco"): CpoMas(NCpo) = "###"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaAgencia": CpoTxt(NCpo) = TblConsDoc("RemessaAgencia"): CpoMas(NCpo) = "#######"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaConta": CpoTxt(NCpo) = TblConsDoc("RemessaConta"): CpoMas(NCpo) = "######"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaData": CpoTxt(NCpo) = TblConsDoc("RemessaData"): CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "RetornoData": CpoTxt(NCpo) = TblConsDoc("RetornoData"): CpoMas(NCpo) = "##/##/####"
                NCpo = NCpo + 1: Cpo(NCpo) = "NotasQuantidade": CpoTxt(NCpo) = TblConsDoc("NotasQuantidade"): CpoMas(NCpo) = "99#"
                NCpo = NCpo + 1: Cpo(NCpo) = "NotasNumeracao": CpoTxt(NCpo) = "PAGAMENTO A MENOR-SALDO:" + LblSaldo + " PAGO:" + TxtValorPago: CpoMas(NCpo) = "A256"
                NCpo = NCpo + 1: Cpo(NCpo) = "FinanceiroOk": CpoTxt(NCpo) = TblConsDoc("FinanceiroOk"): CpoMas(NCpo) = "A1"
                NCpo = NCpo + 1: Cpo(NCpo) = "RemessaOK": CpoTxt(NCpo) = TblConsDoc("RemessaOk"): CpoMas(NCpo) = "A1"
                On Error GoTo 0
                GoSub IncluirDocumento
                '********************************************************************************************************************
                SQL = "UPDATE CartDocumento SET " + Chr(13)
                SQL = SQL + "Local  = " + MSqlStr(TxtLocal) + " , " + Chr(13)
                SQL = SQL + "TipoRecebimento  = " + MSqlStr(TxtTipoRecebimento) + " , " + Chr(13)
                SQL = SQL + "Observacao  = " + MSqlStr(TxtObservacao) + " , " + Chr(13)
                MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
                SQL = SQL + "Pagamento = " + MascRetSql + " , " + Chr(13)
                SQL = SQL + "ValorPago = Valor , " + Chr(13)
                SQL = SQL + "ValorJuros  = " + MSqlStr("0") + " , " + Chr(13)
                SQL = SQL + "ValorDescontos  = " + MSqlStr("0") + " " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Registro = " + AspTip + CpoTxt(1) + AspTip
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = "UPDATE CartDocumento SET " + Chr(13)
                SQL = SQL + "Observacao  = " + MSqlStr(TxtObservacao) + " , " + Chr(13)
                MascTip = "9999999999#.##": MascCpo = Saldo: Mascara
                SQL = SQL + "Valor = Valor - " + AspTip + MascRet + AspTip + " " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Registro = " + AspTip + TblConsDoc("Registro") + AspTip
                AbreTabela.SqlSELECT (SQL)
                GoTo 1000
                '********************************************************************************************************************
            End If
        End If
        TblConsDoc.MoveNext
    Wend
1000
    Set TblConsDoc = Nothing
    Arquivo.CommitTrans
    'TxtVinculo = ""
    'LblVinculo = ""
    'TxtEmiMin = ""
    'TxtEmiMax = ""
    'ListaEspecie.Clear
    'ListaEspecieSelecionado.Clear
    'LblSaldo = ""
    TxtValorPago = ""
    'LblVinculoDescricao = ""
    'TxtObservacao = ""
    Me.Show
    DoEvents
    TxtValorPago.SetFocus
    CarregaSaldo
    Screen.MousePointer = 0
    Exit Sub
ErroNull:
    CpoTxt(NCpo) = ""
    Resume Next
IncluirDocumento:
    '********************************************* MULTIUSUARIO *****************************************************************
    Mult = False
10
    SQL = "SELECT * FROM CartDocumento WHERE Registro = " + MSqlStr(Registro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Mult = True
        '************************************************************************************************************************
        Registro = PSqlRegSeq("CartDocumento")
        CpoTxt(1) = Registro
        '************************************************************************************************************************
        GoTo 10
    End If
    Set TblCons = Nothing
    SQL = "INSERT INTO CartDocumento(" + Chr(13)
    CpoOk = False
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If CpoOk = True Then SQL = SQL + " , " + Chr(13)
            CpoOk = True
            SQL = SQL + Cpo(A)
        End If
    Next A
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + "VALUES( " + Chr(13)
    CpoOk = False
    For A = 1 To NCpo
        If Trim(CpoTxt(A)) <> "" Then
            If CpoOk = True Then SQL = SQL + " , " + Chr(13)
            CpoOk = True
            If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                CpoDad = AspTip + Trim(MascRet) + AspTip
                SQL = SQL + CpoDad
            End If
            If Left(CpoMas(A), 1) = "A" Then
                CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                CpoDad = AspTip + CpoTxt(A) + AspTip
                SQL = SQL + CpoDad
            End If
            If CpoMas(A) = "##/##/####" Then
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                CpoDad = MascRetSql
                SQL = SQL + CpoDad
            End If
        End If
    Next A
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
