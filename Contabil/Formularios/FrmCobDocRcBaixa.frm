VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCobDocRcBaixa 
   Caption         =   "Inclusão de Documentos RC - Recebimento Parcial"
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
   Icon            =   "FrmCobDocRcBaixa.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame 
      Height          =   5955
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.Frame Frame1 
         Height          =   1740
         Left            =   8670
         TabIndex        =   46
         Top             =   2400
         Width           =   2600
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
            TabIndex        =   48
            Top             =   880
            Width           =   615
         End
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
            TabIndex        =   47
            Top             =   150
            Width           =   615
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "&Tipo de Movimento : "
            Height          =   210
            Left            =   100
            TabIndex        =   52
            Top             =   180
            Width           =   1470
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "&Banco Financeiro : "
            Height          =   210
            Left            =   100
            TabIndex        =   51
            Top             =   880
            Width           =   1395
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
            TabIndex        =   50
            Top             =   510
            Width           =   2490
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
            TabIndex        =   49
            Top             =   1250
            Width           =   2490
         End
      End
      Begin VB.TextBox TxtDocBusca 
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
         Left            =   1710
         MaxLength       =   8
         TabIndex        =   45
         Top             =   2070
         Width           =   960
      End
      Begin VB.TextBox TxtLoja 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4830
         MaxLength       =   2
         TabIndex        =   4
         ToolTipText     =   "870"
         Top             =   870
         Width           =   420
      End
      Begin VB.TextBox TxtConta 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7170
         MaxLength       =   10
         TabIndex        =   26
         Top             =   2070
         Width           =   1290
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1710
         MaxLength       =   10
         TabIndex        =   2
         ToolTipText     =   "F1-Somente espécie DV"
         Top             =   870
         Width           =   1200
      End
      Begin VB.TextBox TxtCartao 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1710
         MaxLength       =   7
         TabIndex        =   12
         Top             =   1470
         Width           =   840
      End
      Begin VB.TextBox TxtResponsavel 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1710
         MaxLength       =   7
         TabIndex        =   15
         Top             =   1770
         Width           =   840
      End
      Begin VB.TextBox TxtCnpjCpf 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1710
         MaxLength       =   18
         TabIndex        =   8
         Top             =   1170
         Width           =   2160
      End
      Begin VB.TextBox TxtDocumento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1710
         MaxLength       =   8
         TabIndex        =   18
         Top             =   2070
         Width           =   960
      End
      Begin VB.TextBox TxtEspecie 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3270
         MaxLength       =   2
         TabIndex        =   20
         Top             =   2070
         Width           =   420
      End
      Begin VB.TextBox TxtBanco 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4260
         MaxLength       =   3
         TabIndex        =   22
         Top             =   2070
         Width           =   580
      End
      Begin VB.TextBox TxtAgencia 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5670
         MaxLength       =   7
         TabIndex        =   24
         Top             =   2070
         Width           =   840
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   4830
         MaxLength       =   30
         TabIndex        =   10
         Top             =   1170
         Width           =   3600
      End
      Begin VB.TextBox TxtFicha 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7080
         MaxLength       =   30
         TabIndex        =   6
         ToolTipText     =   "870"
         Top             =   870
         Width           =   1350
      End
      Begin VB.TextBox TxtEntrada 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1710
         MaxLength       =   10
         TabIndex        =   28
         Top             =   2670
         Width           =   1100
      End
      Begin VB.TextBox TxtEmissao 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3630
         MaxLength       =   10
         TabIndex        =   30
         Top             =   2670
         Width           =   1100
      End
      Begin VB.TextBox TxtVencimento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5490
         MaxLength       =   10
         TabIndex        =   32
         Top             =   2670
         Width           =   1100
      End
      Begin VB.TextBox TxtPagamento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7350
         MaxLength       =   10
         TabIndex        =   34
         Top             =   2640
         Width           =   1100
      End
      Begin VB.TextBox TxtValor 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1710
         MaxLength       =   16
         TabIndex        =   36
         Top             =   2970
         Width           =   1920
      End
      Begin VB.TextBox TxtCobrador 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2115
         MaxLength       =   2
         TabIndex        =   38
         Top             =   3570
         Width           =   420
      End
      Begin VB.TextBox TxtAlinea 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2115
         MaxLength       =   2
         TabIndex        =   41
         Top             =   3870
         Width           =   420
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   43
         Top             =   5070
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   150
         Top             =   5370
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   3
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocRcBaixa.frx":08CA
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocRcBaixa.frx":0BE6
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocRcBaixa.frx":0F02
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1800
         Left            =   8730
         Picture         =   "FrmCobDocRcBaixa.frx":121E
         Stretch         =   -1  'True
         Top             =   450
         Width           =   2550
      End
      Begin VB.Label LblLoja 
         AutoSize        =   -1  'True
         Caption         =   "&Loja :"
         Height          =   210
         Left            =   4230
         TabIndex        =   3
         Top             =   870
         Width           =   390
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "&Conta:"
         Height          =   210
         Left            =   6600
         TabIndex        =   25
         Top             =   2100
         Width           =   465
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   555
         TabIndex        =   1
         ToolTipText     =   "870"
         Top             =   870
         Width           =   690
      End
      Begin VB.Label LblCartao 
         AutoSize        =   -1  'True
         Caption         =   "&Cartão :"
         Height          =   210
         Left            =   555
         TabIndex        =   11
         Top             =   1470
         Width           =   570
      End
      Begin VB.Label LblCartaoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2550
         TabIndex        =   13
         Top             =   1470
         Width           =   5895
      End
      Begin VB.Label LblResponsável 
         AutoSize        =   -1  'True
         Caption         =   "&Responsável :"
         Height          =   210
         Left            =   555
         TabIndex        =   14
         Top             =   1770
         Width           =   1035
      End
      Begin VB.Label LblResponsavelDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2550
         TabIndex        =   16
         Top             =   1770
         Width           =   5895
      End
      Begin VB.Label LblCnpfCpf 
         AutoSize        =   -1  'True
         Caption         =   "&Cnpf/Cpf :"
         Height          =   210
         Left            =   555
         TabIndex        =   7
         Top             =   1170
         Width           =   735
      End
      Begin VB.Label LblDocumento 
         AutoSize        =   -1  'True
         Caption         =   "&Documento :"
         Height          =   210
         Left            =   555
         TabIndex        =   17
         Top             =   2070
         Width           =   900
      End
      Begin VB.Label LblEspécie 
         AutoSize        =   -1  'True
         Caption         =   "&Esp :"
         Height          =   210
         Left            =   2865
         TabIndex        =   19
         Top             =   2100
         Width           =   360
      End
      Begin VB.Label LblBanco 
         AutoSize        =   -1  'True
         Caption         =   "&Bco :"
         Height          =   210
         Left            =   3840
         TabIndex        =   21
         Top             =   2100
         Width           =   375
      End
      Begin VB.Label LblAgência 
         AutoSize        =   -1  'True
         Caption         =   "&Agência :"
         Height          =   210
         Left            =   4920
         TabIndex        =   23
         Top             =   2100
         Width           =   690
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   4200
         TabIndex        =   9
         Top             =   1200
         Width           =   495
      End
      Begin VB.Label LblFicha 
         AutoSize        =   -1  'True
         Caption         =   "&Ficha :"
         Height          =   210
         Left            =   6390
         TabIndex        =   5
         Top             =   870
         Width           =   480
      End
      Begin VB.Label LblEntrada 
         AutoSize        =   -1  'True
         Caption         =   "&Entrada :"
         Height          =   210
         Left            =   555
         TabIndex        =   27
         Top             =   2670
         Width           =   645
      End
      Begin VB.Label LblEmissão 
         AutoSize        =   -1  'True
         Caption         =   "&Emissão:"
         Height          =   210
         Left            =   2970
         TabIndex        =   29
         Top             =   2700
         Width           =   645
      End
      Begin VB.Label LblVencimento 
         AutoSize        =   -1  'True
         Caption         =   "&Vencto:"
         Height          =   210
         Left            =   4890
         TabIndex        =   31
         Top             =   2700
         Width           =   570
      End
      Begin VB.Label LblPagamento 
         AutoSize        =   -1  'True
         Caption         =   "&Pagto:"
         Height          =   210
         Left            =   6810
         TabIndex        =   33
         Top             =   2700
         Width           =   450
      End
      Begin VB.Label LblValor 
         AutoSize        =   -1  'True
         Caption         =   "&Valor :"
         Height          =   210
         Left            =   555
         TabIndex        =   35
         Top             =   2970
         Width           =   480
      End
      Begin VB.Label LblCobrador 
         AutoSize        =   -1  'True
         Caption         =   "&Local de Cobrança :"
         Height          =   210
         Left            =   555
         TabIndex        =   37
         Top             =   3600
         Width           =   1455
      End
      Begin VB.Label LblCobradorDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2580
         TabIndex        =   39
         Top             =   3570
         Width           =   5895
      End
      Begin VB.Label LblAlínea 
         AutoSize        =   -1  'True
         Caption         =   "&Alínea :"
         Height          =   210
         Left            =   555
         TabIndex        =   40
         Top             =   3900
         Width           =   540
      End
      Begin VB.Label LblAlineaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2580
         TabIndex        =   42
         Top             =   3870
         Width           =   5895
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   44
      Top             =   0
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdBaixa"
            Object.ToolTipText     =   "Baixa do Rec.Parcial"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   3
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCobDocRcBaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ChaveDoc As String
Dim Opcao As String
Dim Registro As String
Dim TblCobDoc As Recordset
Dim TblCobDocAux As Recordset
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    TxtDocBusca.Visible = False
    Ativa_Botao
    '********************** READ ******************************************************
    Call Vinculo_Log(Me, "R", , TblWorkEmp("Empresa"))
    DescricaoTipomovimento
    DescricaoBancoFin
    '**********************************************************************************
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Documentos em Cobrança - Inclusão de Documentos RC - Recebimento Parcial"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Documentos em Cobrança - Inclusão de Documentos RC - Recebimento Parcial"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    MensStatusBar ""
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Limpa_Campos
    Desativa_Campos
    TxtLoja = ""
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    If Opcao = "A" Then
        TxtPagamento.Enabled = True
    Else
        TxtDocumento.Enabled = True
        TxtLoja.Enabled = True
        TxtCartao.Enabled = True
        TxtResponsavel.Enabled = True
        TxtCnpjCpf.Enabled = True
        'TxtEspecie.Enabled = True
        'TxtBanco.Enabled = True
        'TxtAgencia.Enabled = True
        'TxtConta.Enabled = True
        TxtNome.Enabled = True
        TxtFicha.Enabled = True
        TxtEntrada.Enabled = True
        'TxtEmissao.Enabled = True
        'TxtVencimento.Enabled = True
        TxtValor.Enabled = True
        TxtTipoMovimento.Enabled = True
        TxtBancoFin.Enabled = True
        'TxtCheckout.Enabled = True
        'TxtCobrador.Enabled = True
        'TxtAlinea.Enabled = True
        'TxtAlterado.Enabled = True
    End If
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtLoja.Enabled = False
    TxtCartao.Enabled = False
    TxtResponsavel.Enabled = False
    TxtCnpjCpf.Enabled = False
    TxtDocumento.Enabled = False
    TxtEspecie.Enabled = False
    TxtBanco.Enabled = False
    TxtAgencia.Enabled = False
    TxtConta.Enabled = False
    TxtNome.Enabled = False
    TxtFicha.Enabled = False
    TxtEntrada.Enabled = False
    TxtEmissao.Enabled = False
    TxtVencimento.Enabled = False
    TxtPagamento.Enabled = False
    TxtValor.Enabled = False
    TxtTipoMovimento.Enabled = False
    TxtBancoFin.Enabled = False
    TxtCobrador.Enabled = False
    TxtAlinea.Enabled = False
End Sub
Private Sub Limpa_Campos()
    TxtDocBusca = ""
    TxtRegistro = ""
    TxtLoja = ""
    TxtCartao = ""
    TxtResponsavel = ""
    TxtCnpjCpf = ""
    TxtDocumento = ""
    TxtEspecie = ""
    TxtBanco = ""
    TxtAgencia = ""
    TxtConta = ""
    TxtNome = ""
    TxtFicha = ""
    TxtEntrada = ""
    TxtEmissao = ""
    TxtVencimento = ""
    TxtPagamento = ""
    TxtValor = ""
    TxtCobrador = ""
    TxtAlinea = ""
    LblCartaoDescricao.Caption = ""
    LblResponsavelDescricao.Caption = ""
    LblCobradorDescricao.Caption = ""
    LblAlineaDescricao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    TxtDocBusca.Visible = False
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdBaixa" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtDocBusca.Visible = True
        TxtDocBusca.SetFocus
        Gravar.Caption = "&Baixar"
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM CobDoc WHERE Registro = " + AspTip + TblCobDoc("Registro") + AspTip
    Set TblCobDocAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCobDocAux("Registro"))) Then TxtRegistro = TblCobDocAux("Registro") Else TxtRegistro = ""
    If Not (IsNull(TblCobDocAux("Loja"))) Then TxtLoja = TblCobDocAux("Loja") Else TxtLoja = ""
    If Not (IsNull(TblCobDocAux("Cartao"))) Then TxtCartao = TblCobDocAux("Cartao") Else TxtCartao = ""
    If Not (IsNull(TblCobDocAux("Responsavel"))) Then TxtResponsavel = TblCobDocAux("Responsavel") Else TxtResponsavel = ""
    If Not (IsNull(TblCobDocAux("CnpjCpf"))) Then TxtCnpjCpf = TblCobDocAux("CnpjCpf") Else TxtCnpjCpf = ""
    If Not (IsNull(TblCobDocAux("Documento"))) Then TxtDocumento = TblCobDocAux("Documento") Else TxtDocumento = ""
    If Not (IsNull(TblCobDocAux("Especie"))) Then TxtEspecie = TblCobDocAux("Especie") Else TxtEspecie = ""
    If Not (IsNull(TblCobDocAux("Banco"))) Then TxtBanco = TblCobDocAux("Banco") Else TxtBanco = ""
    If Not (IsNull(TblCobDocAux("Agencia"))) Then TxtAgencia = TblCobDocAux("Agencia") Else TxtAgencia = ""
    If Not (IsNull(TblCobDocAux("Conta"))) Then TxtConta = TblCobDocAux("Conta") Else TxtConta = ""
    If Not (IsNull(TblCobDocAux("Nome"))) Then TxtNome = TblCobDocAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCobDocAux("Ficha"))) Then TxtFicha = TblCobDocAux("Ficha") Else TxtFicha = ""
    If Not (IsNull(TblCobDocAux("Entrada"))) Then TxtEntrada = TblCobDocAux("Entrada") Else TxtEntrada = ""
    If Not (IsNull(TblCobDocAux("Emissao"))) Then TxtEmissao = TblCobDocAux("Emissao") Else TxtEmissao = ""
    If Not (IsNull(TblCobDocAux("Vencimento"))) Then TxtVencimento = TblCobDocAux("Vencimento") Else TxtVencimento = ""
    If Not (IsNull(TblCobDocAux("Pagamento"))) Then TxtPagamento = TblCobDocAux("Pagamento") Else TxtPagamento = ""
    If Not (IsNull(TblCobDocAux("Valor"))) Then MascTip = "999999999999#,##": MascCpo = TblCobDocAux("Valor"): Mascara: TxtValor = MascRet
    If Not (IsNull(TblCobDocAux("Checkout"))) Then TxtCheckout = TblCobDocAux("Checkout") Else TxtCheckout = ""
    If Not (IsNull(TblCobDocAux("TipoMovimento"))) Then TxtTipoMovimento = TblCobDocAux("TipoMovimento") Else TxtTipoMovimento = ""
    If Not (IsNull(TblCobDocAux("BancoFin"))) Then TxtBancoFin = TblCobDocAux("BancoFin") Else TxtBancoFin = ""
    If Not (IsNull(TblCobDocAux("Cobrador"))) Then TxtCobrador = TblCobDocAux("Cobrador") Else TxtCobrador = ""
    If Not (IsNull(TblCobDocAux("Alinea"))) Then TxtAlinea = TblCobDocAux("Alinea") Else TxtAlinea = ""
    If Not (IsNull(TblCobDocAux("Alterado"))) Then TxtAlterado = TblCobDocAux("Alterado") Else TxtAlterado = ""
    DescricaoCartao
    DescricaoResponsavel
    DescricaoCobrador
    DescricaoAlinea
    DescricaoTipomovimento
    DescricaoBancoFin
    Registro = TxtRegistro
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************************
    SQL = "SELECT CgcCpf FROM CadCliente WHERE Cartao = " + AspTip + TxtResponsavel + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Responsavel = TblCons("CgcCpf")
    Set TblCons = Nothing
    MascTip = "999999999999#.##": MascCpo = Abs(Val(TxtValor)): Mascara: TxtValor = "-" + Trim(MascRet)
    If Opcao = "I" Then
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        On Error GoTo 10
        IncOk = 0
10
        SQL = "SELECT * FROM CobDoc WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
            IncOk = 1
            GoTo 10
        End If
        Set TblCons = Nothing
        ItemOk = 0
        SQL = "INSERT INTO CobDoc(" + Chr(13)
        If TxtRegistro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Registro" + Chr(13)
            ItemOk = 1
        End If
        If TxtLoja <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Loja" + Chr(13)
            ItemOk = 1
        End If
        If TxtCartao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Cartao" + Chr(13)
            ItemOk = 1
        End If
        If TxtResponsavel <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Responsavel" + Chr(13)
            ItemOk = 1
        End If
        If TxtCnpjCpf <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "CnpjCpf" + Chr(13)
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "CnpjCpfResponsavel" + Chr(13)
            ItemOk = 1
        End If
        If TxtDocumento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Documento" + Chr(13)
            ItemOk = 1
        End If
        If TxtEspecie <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Especie" + Chr(13)
            ItemOk = 1
        End If
        If TxtBanco <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Banco" + Chr(13)
            ItemOk = 1
        End If
        If TxtAgencia <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Agencia" + Chr(13)
            ItemOk = 1
        End If
        If TxtConta <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Conta" + Chr(13)
            ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Nome" + Chr(13)
            ItemOk = 1
        End If
        If TxtFicha <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Ficha" + Chr(13)
            ItemOk = 1
        End If
        If TxtEntrada <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Entrada" + Chr(13)
            ItemOk = 1
        End If
        If TxtEmissao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Emissao" + Chr(13)
            ItemOk = 1
        End If
        If TxtVencimento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Vencimento" + Chr(13)
            ItemOk = 1
        End If
        If TxtPagamento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Pagamento" + Chr(13)
            ItemOk = 1
        End If
        If TxtPagamento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Liberacao" + Chr(13)
            ItemOk = 1
        End If
        If TxtValor <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Valor" + Chr(13)
            ItemOk = 1
        End If
        If TxtCobrador <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Cobrador" + Chr(13)
            ItemOk = 1
        End If
        If TxtAlinea <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Alinea" + Chr(13)
            ItemOk = 1
        End If
        SQL = SQL + ",Alterado" + Chr(13)
        SQL = SQL + ") " + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
        ItemOk = 0
        If TxtRegistro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + AspTip + TxtRegistro + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtLoja <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + AspTip + TxtLoja + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtCartao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + MSqlStr(TxtCartao) + Chr(13): ItemOk = 1
        End If
        If TxtResponsavel <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtResponsavel + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtCnpjCpf <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtCnpjCpf + AspTip + Chr(13): ItemOk = 1
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + Responsavel + AspTip + Chr(13): ItemOk = 1
            Set TblCons = Nothing
        End If
        If TxtDocumento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + MSqlStr(TxtDocumento) + Chr(13): ItemOk = 1
        End If
        If TxtEspecie <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + MSqlStr(TxtEspecie) + Chr(13): ItemOk = 1
        End If
        If TxtBanco <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtBanco + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtAgencia <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtAgencia + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtConta <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtConta + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtNome + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtFicha <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtFicha + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtEntrada <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEntrada: Mascara
            SQL = SQL + MascRetSql: ItemOk = 1
        End If
        If TxtEmissao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEmissao: Mascara
            SQL = SQL + MascRetSql: ItemOk = 1
        End If
        If TxtVencimento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtVencimento: Mascara
            SQL = SQL + MascRetSql: ItemOk = 1
        End If
        If TxtPagamento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtPagamento: Mascara
            SQL = SQL + MascRetSql: ItemOk = 1
        End If
        If TxtPagamento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtPagamento: Mascara
            SQL = SQL + MascRetSql: ItemOk = 1
        End If
        If TxtValor <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtValor + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtCobrador <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtCobrador + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtAlinea <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtAlinea + AspTip + Chr(13): ItemOk = 1
        End If
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(CDate(Date)): Mascara
        SQL = SQL + ", " + MascRetSql
        SQL = SQL + ") "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If EmpresaFixa = "00" Then
            '********************************************************************************************************************
            '************************************* GERANDO CobDocINC ************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO CobDocInc (" + Chr(13)
            SQL = SQL + "Registro ," + Chr(13)
            SQL = SQL + "Usuario )" + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + AspTip + TxtRegistro + AspTip + " ," + Chr(13)
            SQL = SQL + AspTip + UsuarioOracle + AspTip + " )"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        If IncOk = 1 Then
            MsgBox "Código Mudado ...", vbInformation, "Atenção !!!"
        End If
        On Error GoTo 0
    End If
    If Opcao = "E" Then
        SQL = "DELETE FROM CobDoc WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
    End If
    If Opcao = "A" Or Opcao = "L" Or Opcao = "C" Then
        SQL = "UPDATE CobDoc SET "
        ItemOk = 0
        If TxtRegistro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Registro = " + MSqlStr(TxtRegistro) + Chr(13): ItemOk = 1
        End If
        If TxtLoja <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Loja = " + AspTip + TxtLoja + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtCartao <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Cartao = " + MSqlStr(TxtCartao) + Chr(13): ItemOk = 1
        End If
        If TxtResponsavel <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Responsavel = " + AspTip + TxtResponsavel + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtCnpjCpf <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "CnpjCpf = " + MSqlStr(TxtCnpjCpf) + Chr(13): ItemOk = 1
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "CnpjCpfResponsavel = " + AspTip + Responsavel + AspTip + Chr(13): ItemOk = 1
            Set TblCons = Nothing
        End If
        If TxtDocumento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Documento = " + MSqlStr(TxtDocumento) + Chr(13): ItemOk = 1
        End If
        If TxtEspecie <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Especie = " + MSqlStr(TxtEspecie) + Chr(13): ItemOk = 1
        End If
        If TxtBanco <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Banco = " + AspTip + TxtBanco + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtAgencia <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Agencia = " + AspTip + TxtAgencia + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtConta <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Conta = " + AspTip + TxtConta + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Nome = " + AspTip + TxtNome + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtFicha <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Ficha = " + AspTip + TxtFicha + AspTip + Chr(13): ItemOk = 1
        End If
        If Val(TxtEntrada) <> 0 Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEntrada: Mascara
            SQL = SQL + "Entrada = " + MascRetSql: ItemOk = 1
        End If
        If Val(TxtEmissao) <> 0 Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtEmissao: Mascara
            SQL = SQL + "Emissao = " + MascRetSql: ItemOk = 1
        End If
        If Val(TxtVencimento) <> 0 Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtVencimento: Mascara
            SQL = SQL + "Vencimento = " + MascRetSql: ItemOk = 1
        End If
        If Val(TxtPagamento) <> 0 Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtPagamento: Mascara
            SQL = SQL + "Pagamento = " + MascRetSql: ItemOk = 1
        Else
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Pagamento = Null ": ItemOk = 1
        End If
        If Val(TxtPagamento) <> 0 Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TxtPagamento: Mascara
            SQL = SQL + "Liberacao = " + MascRetSql: ItemOk = 1
        Else
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Liberacao = Null ": ItemOk = 1
        End If
        If TxtValor <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Valor = " + AspTip + TxtValor + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtCobrador <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Cobrador = " + AspTip + TxtCobrador + AspTip + Chr(13): ItemOk = 1
        End If
        If TxtAlinea <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Alinea = " + AspTip + TxtAlinea + AspTip + Chr(13): ItemOk = 1
        End If
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(CDate(Date)): Mascara
        SQL = SQL + ", Alterado = " + MascRetSql
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        On Error GoTo 0
    End If
    Screen.MousePointer = 0
    GoTo ExitSub
1000
    Screen.MousePointer = 0
    Erro = Err.Description
    If Err.Number = -2147467259 Then
        Cpo1 = InStr(Erro, ".") + 1
        Cpot = InStr(Cpo1, Erro, "'") - Cpo1
        MsgBox "Campo " + Mid(Erro, Cpo1, Cpot) + " deve conter dados." + Chr(13) + Chr(13) + "NÃO Gravado  !!!", vbExclamation, "Atenção !!!"
    Else
        MsgBox "Erro: " + CStr(Err.Number) + Chr(13) + "Descrição: " + CStr(Erro), vbExclamation
    End If
ExitSub:
     If TxtEspecie = UCase("RC") Then
        SQL = "SELECT Registro FROM CobDoc WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            SQL = "UPDATE  CobDocReciboItem SET "
            SQL = SQL + " RegDocumento = " + MSqlStr(TxtRegistro)
            SQL = SQL + " WHERE Sequencia = " + MSqlStr(TxtDocumento)
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = "UPDATE  CobDocReciboItem SET "
            SQL = SQL + " RegDocumento = " + MSqlStr("0000000000")
            SQL = SQL + " WHERE Sequencia = " + MSqlStr(TxtDocumento)
            AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************************
        If MVal(TxtPagamento) <> 0 Then
            SQL = " UPDATE CobDoc SET " + Chr(13)
            SQL = SQL + " BaixaOk = " + MSqlStr("X") + "," + Chr(13)
            SQL = SQL + " TipoMovimento = " + MSqlStr(TxtTipoMovimento) + "," + Chr(13)
            SQL = SQL + " BancoFin = " + MSqlStr(TxtBancoFin) + "," + Chr(13)
            SQL = SQL + " Deposito = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
        End If
    End If
End Sub
Private Sub Botao_Gravar()
    If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
    If TxtLoja = "" Then TxtLoja.SetFocus: Exit Sub
    If TxtCartao = "" Then TxtCartao.SetFocus: Exit Sub
    If TxtResponsavel = "" Then TxtResponsavel.SetFocus: Exit Sub
    If TxtCnpjCpf = "" Then TxtCnpjCpf.SetFocus: Exit Sub
    If TxtDocumento = "" Then TxtDocumento.SetFocus: Exit Sub
    If TxtEspecie = "" Then TxtEspecie.SetFocus: Exit Sub
    If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
    If TxtAgencia = "" Then TxtAgencia.SetFocus: Exit Sub
    If TxtConta = "" Then TxtConta.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    'If TxtFicha = "" Then TxtFicha.SetFocus: Exit Sub
    If TxtEntrada = "" Then TxtEntrada.SetFocus: Exit Sub
    If TxtEmissao = "" Then TxtEmissao.SetFocus: Exit Sub
    If TxtVencimento = "" Then TxtVencimento.SetFocus: Exit Sub
    'If TxtPagamento = "" Then TxtPagamento.SetFocus: Exit Sub
    If TxtValor = "" Then TxtValor.SetFocus: Exit Sub
    If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: Exit Sub
    If TxtBancoFin = "" Then TxtBancoFin.SetFocus: Exit Sub
    'If TxtCheckout = "" Then TxtCheckout.SetFocus: Exit Sub
    'If TxtCobrador = "" Then TxtCobrador.SetFocus: Exit Sub
    'If TxtAlinea = "" Then TxtAlinea.SetFocus: Exit Sub
    'If TxtAlterado = "" Then TxtAlterado.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub Gravar_Click()
    '*********************** WRITE *****************************************************
    Ms = "TipoMovimento=" + TxtTipoMovimento + ","
    Ms = Ms + "BancoFin=" + TxtBancoFin
    Call Vinculo_Log(Me, "W", Ms, TblWorkEmp("Empresa"))
    '**********************************************************************************
    Gravar_Tabela
    Limpa_Campos
    Gravar.Enabled = False
    If Opcao <> "A" Then
        TxtRegistro.SetFocus
    Else
        TxtDocBusca.Visible = True
        TxtDocBusca.SetFocus
    End If
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        If Opcao <> "A" Then
            TxtRegistro.SetFocus
        Else
            TxtDocBusca.Visible = True
            TxtDocBusca.SetFocus
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "I" Then
        '************************************************************************************************************************
        SQL = "SELECT MAX(CobDoc.Registro) FROM CobDoc "
        If EmpresaFixa = "00" Then
            SQL = SQL + "WHERE Registro >=" + AspTip + "0000000000" + AspTip + " AND Registro <=" + AspTip + "00" + "99999999" + AspTip
        Else
            SQL = SQL + "WHERE Registro >=" + AspTip + TblWorkEmp("Empresa") + "00000000" + AspTip + " AND Registro <=" + AspTip + TblWorkEmp("Empresa") + "99999999" + AspTip
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Registro = 0
        If Not IsNull(TblCons(0)) Then
            If Not (TblCons.EOF) Then
                Registro = Val(TblCons(0)) + 1
            Else
                Registro = 1
            End If
        End If
        MascTip = "##########": MascCpo = Registro: Mascara: TxtRegistro = MascRet
        Set TblCons = Nothing
    End If
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        Transfer = "Especie DV"
        FrmGridCobDoc.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtRegistro = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtRegistro = "" Then Exit Sub
    If Opcao = "I" Then
        TxtEspecie = UCase("RC")
        TxtBanco = "000"
        TxtAgencia = "000000"
        TxtConta = "00000000"
        TxtCobrador = "00"
        TxtAlinea = "00"
    End If
    MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    SQL = "SELECT Registro,Especie,Pagamento, Loja  FROM CobDoc WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
    If Not (TblCobDoc.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
            Limpa_Campos
            TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Or Opcao = "B" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Then
            If TblCobDoc("Especie") <> UCase("RC") Then
                MsgBox "NÃO é Documento RC ...", vbCritical, "Atenção !!!"
                TxtRegistro.SetFocus
                Exit Sub
            End If
            If Not IsNull(TblCobDoc("Pagamento")) Then
                If Val(TblCobDoc("Pagamento")) <> 0 Then
                    MsgBox "Documento já Baixado" + Chr(13) + Chr(13) + "Altere data se necessário ...", vbInformation, "Atenção !!!"
                End If
            End If
        End If
        If Opcao = "A" Or Opcao = "L" Or Opcao = "E" Then
            If EmpresaFixa <> "00" Then
                If TblCobDoc("Loja") <> TblWorkEmp("Empresa") Then
                    MsgBox "Documento NÃO pertence a sua Loja ...", vbCritical, "Atenção !!!"
                    TxtRegistro.SetFocus
                    Exit Sub
                End If
            End If
        End If
        If Opcao = "A" Or Opcao = "L" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "L" Or Opcao = "E" Or Opcao = "V" Or Opcao = "B" Then
            MsgBox "Não Cadastrado ...", vbInformation, "Atenção !!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
    
    If TxtPagamento = "" Then
        TxtPagamento = CStr(TblWorkEmp("Data"))
    End If

End Sub
Private Sub TxtLoja_GotFocus()
    If Opcao = "I" And TxtLoja = "" Then TxtLoja = TblWorkEmp("Empresa")
    TxtLoja.SelStart = 0
    TxtLoja.SelLength = Len(TxtLoja)
    TxtLoja.BackColor = &H80000016
End Sub
Private Sub TxtLoja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLoja_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLoja_LostFocus()
    TxtLoja.BackColor = &H80000005
    If Len(TxtLoja) <> 0 Then
        MascTip = "##": MascCpo = TxtLoja: Mascara: TxtLoja = MascRet
        If EmpresaFixa <> "00" Then
            If TxtLoja <> TblWorkEmp("Empresa") Then
                MsgBox "Obrigatório ser Loja  " + TblWorkEmp("Empresa"), vbCritical, "Atenção !!!"
                TxtLoja.SetFocus
            End If
        End If
    End If
End Sub
Private Sub TxtCartao_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCartao.SelStart = 0
    TxtCartao.SelLength = Len(TxtCartao)
    TxtCartao.BackColor = &H80000016
End Sub
Private Sub TxtCartao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCartao = ""
        FocoPoint = True
        Set Foco = Me.TxtCartao
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCartao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCartao_LostFocus()
    TxtCartao.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCartao) <> 0 Then
        MascTip = "#######": MascCpo = TxtCartao: Mascara: TxtCartao = MascRet
        DescricaoCartao
    End If
End Sub
Private Sub DescricaoCartao()
    On Error Resume Next
    If Val(TxtCartao) = 0 Then
        LblCartaoDescricao.Caption = "DOCUMENTO DE CLIENTE SEM CARTÃO"
        Exit Sub
    End If
    SQL = "SELECT * FROM CadCliente WHERE Cartao = " + MSqlStr(TxtCartao)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtResponsavel = TxtCartao
        LblResponsavelDescricao.Caption = TblCons("Nome")
        TxtCnpjCpf = TblCons("CgcCpf")
        TxtNome = TblCons("Nome")
        LblCartaoDescricao.Caption = TblCons("Nome")
    Else
        LblCartaoDescricao.Caption = ""
        If TxtCartao <> "" Then
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCartao.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtResponsavel_GotFocus()
    If TxtResponsavel = "" Then TxtResponsavel = TxtCartao
    MensStatusBar "[F1]-Grid"
    TxtResponsavel.SelStart = 0
    TxtResponsavel.SelLength = Len(TxtResponsavel)
    TxtResponsavel.BackColor = &H80000016
End Sub
Private Sub TxtResponsavel_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtResponsavel = ""
        FocoPoint = True
        Set Foco = Me.TxtResponsavel
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtResponsavel_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtResponsavel_LostFocus()
    TxtResponsavel.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtResponsavel) <> 0 Then
        MascTip = "#######": MascCpo = TxtResponsavel: Mascara: TxtResponsavel = MascRet
        DescricaoResponsavel
    End If
End Sub
Private Sub DescricaoResponsavel()
    On Error Resume Next
    If (Opcao = "I" Or Opcao = "A" Or Opcao = "L" Or Opcao = "B") And TxtResponsavel <> "" And Val(TxtResponsavel) = 0 Then
        MsgBox "Obrigatório existir um cliente responsável", vbCritical, "Atenção !!!"
        TxtResponsavel.SetFocus
        Exit Sub
    End If
    SQL = "SELECT * FROM CadCliente WHERE Cartao = " + AspTip + TxtResponsavel + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblResponsavelDescricao.Caption = TblCons("Nome")
    Else
        LblResponsavelDescricao.Caption = ""
        If TxtResponsavel <> "" Then
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtResponsavel.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCnpjCpf.SelStart = 0
    TxtCnpjCpf.SelLength = Len(TxtCnpjCpf)
    TxtCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCnpjCpf = ""
        FocoPoint = True
        Set Foco = Me.TxtCnpjCpf
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    If Len(TxtCnpjCpf) > 0 Then
        MascTip = "##############": MascCpo = TxtCnpjCpf: Mascara: TxtCnpjCpf = MascRet
        CgcCpo = ""
        For A = 1 To Len(TxtCnpjCpf)
            If Mid(TxtCnpjCpf, A, 1) >= "0" And Mid(TxtCnpjCpf, A, 1) <= "9" Then
                CgcCpo = CgcCpo + Mid(TxtCnpjCpf, A, 1)
            End If
        Next A
        GetCgcCpf = TxtCnpjCpf
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
        DescricaoCnpjCpf
    End If
    TxtCnpjCpf.BackColor = &H80000005
End Sub
Private Sub DescricaoCnpjCpf()
    SQL = "SELECT Cartao , Nome  FROM CadCliente WHERE CgcCpf = " + MSqlStr(TxtCnpjCpf)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Cartao = TblCons("Cartao")
        TxtCartao = TblCons("Cartao")
        LblCartaoDescricao.Caption = TblCons("Nome")
    Else
        Cartao = ""
        LblCartaoDescricao.Caption = ""
        Msg = MsgBox("Deseja que o mesmo seja incluido diretamente pelo sistema ???", vbQuestion + vbYesNo, "CLIENTE NÃO CADASTRADO !")
        If Msg = vbNo Then Cartao.SetFocus: Exit Sub
        '************************************************************************************************************************
        Cartao = PSqlRegSeq("CadCliente")
        '************************************************************************************************************************
        'INCLUINDO
        '************************************************************************************************************************
        SQL = "INSERT INTO CadCliente(" + Chr(13)
        SQL = SQL + "Cartao , " + Chr(13)
        SQL = SQL + "CgcCpf , " + Chr(13)
        SQL = SQL + "Cep , " + Chr(13)
        SQL = SQL + "Nome , " + Chr(13)
        SQL = SQL + "Loja , " + Chr(13)
        SQL = SQL + "Tipo , " + Chr(13)
        SQL = SQL + "Observacao , " + Chr(13)
        SQL = SQL + "Inclusao, " + Chr(13)
        SQL = SQL + "UltimaAlteracao) " + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        SQL = SQL + AspTip + Cartao + AspTip + " ," + Chr(13)
        SQL = SQL + AspTip + TxtCnpjCpf + AspTip + " ," + Chr(13)
        SQL = SQL + MSqlStr("00000000") + " ," + Chr(13)
        SQL = SQL + AspTip + "INCLUIDO DIRETAMENTE PELO SISTEMA" + AspTip + " ," + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
        SQL = SQL + AspTip + "00" + AspTip + " ," + Chr(13)
        SQL = SQL + AspTip + "INCLUIDO DIRETAMENTE PELO SISTEMA-" + UsuarioOracle + AspTip + " ," + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql + " ," + Chr(13)
        SQL = SQL + MascRetSql + " )" + Chr(13)
        SQL = Replace(SQL, "''", "'")
        AbreTabela.SqlSELECT (SQL)
        LblCartaoDescricao.Caption = "INCLUIDO DIRETAMENTE PELO SISTEMA"
        TxtCartao = Cartao
    End If
    Set TblCons = Nothing
End Sub
Private Sub TestaDuplo()
    If Opcao <> "I" Then Exit Sub
    If TxtDocumento = "" Then Exit Sub
    If TxtBanco = "" Then Exit Sub
    If TxtAgencia = "" Then Exit Sub
    If TxtConta = "" Then Exit Sub
    If TxtEspecie = "" Then Exit Sub
    SQL = "SELECT Registro , Nome FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Documento =" + MSqlStr(TxtDocumento) + Chr(13)
    SQL = SQL + " AND Especie =" + MSqlStr(TxtEspecie) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox "DOCUMENTO JÁ CADASTRADO " + Chr(13) + Chr(13) + "  REGISTRO  :  " + TblCons("Registro") + Chr(13) + TblCons("Nome"), vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        TxtDocumento.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDocumento_GotFocus()
    TxtDocumento.SelStart = 0
    TxtDocumento.SelLength = Len(TxtDocumento)
    TxtDocumento.BackColor = &H80000016
End Sub
Private Sub TxtDocumento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDocumento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumento_LostFocus()
    If Len(TxtDocumento) <> 0 Then
        MascTip = "########": MascCpo = TxtDocumento: Mascara: TxtDocumento = MascRet
        If Opcao = "A" Then
            VerExistencia
        End If
        If Opcao = "I" Then
            TestaDuplo
        End If
        If TxtEspecie = UCase("RC") Then TestarRc
    End If
    TxtDocumento.BackColor = &H80000005
End Sub
Private Sub TxtEspecie_GotFocus()
    If Opcao = "I" And TxtEspecie = "" Then TxtEspecie = "CH"
    TxtEspecie.SelStart = 0
    TxtEspecie.SelLength = Len(TxtEspecie)
    TxtEspecie.BackColor = &H80000016
End Sub
Private Sub TxtEspecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEspecie_LostFocus()
    TxtEspecie.BackColor = &H80000005
    If TxtEspecie = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CobDocTipo WHERE Codigo = " + MSqlStr(TxtEspecie)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Tipo de Documento Não Cadastrado ...", vbExclamation, "Atenção !!!"
        TxtEspecie.SetFocus
    Else
        If TxtEspecie = UCase("RC") Then TestarRc
    End If
    Set TblCons = Nothing
End Sub
Private Sub TestarRc()
    SQL = "SELECT Sequencia,Local  FROM CobDocReciboItem WHERE Sequencia = " + MSqlStr(TxtDocumento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Recibo NÃO Cadastrado ...", vbExclamation, "Atenção !!!"
        TxtDocumento.SetFocus
    Else
        If TblCons("Local") = "00" Then
            MsgBox "Recibo NÃO Registrado para Cobradores" + Ultimo, vbExclamation, "Atenção !!!"
            TxtDocumento.SetFocus
            Exit Sub
        End If
        TxtCobrador = TblCons("Local")
        DescricaoCobrador
        If Opcao = "I" Then
            If TxtDocumento Mod 50 <> 1 Then
                If TxtDocumento Mod 50 <> 0 Then
                   Bloco = MFormat(TxtDocumento \ 50 + 1, "######")
                Else
                   Bloco = MFormat(TxtDocumento \ 50, "######")
                End If
                SQL = "SELECT MAX(Sequencia) " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + " CobDocReciboItem " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Registro   = " + MSqlStr(Bloco) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " (" + Chr(13)
                SQL = SQL + " Registro   = " + MSqlStr(Bloco) + " AND RegDocumento <> " + MSqlStr("0000000000") + Chr(13)
                SQL = SQL + " OR " + Chr(13)
                SQL = SQL + " INSTR(NVL(Observacao,'  '),'CANCELADO')<>0"
                SQL = SQL + " )"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If MVal(TblCons(0)) <> 0 Then
                    Ultimo = MFormat(MVal(TblCons(0)) + 1, "########")
                Else
                    Ultimo = MFormat((Bloco - 1) * 50 + 1, "########")
                End If
                If TxtDocumento <> Ultimo Then
                    MsgBox "Recibo Fora da Sequencia - Recomendado :" + Ultimo, vbExclamation, "Atenção !!!"
                    TxtDocumento = Ultimo
                    TxtDocumento.SetFocus
                End If
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtBanco_GotFocus()
    TxtBanco.SelStart = 0
    TxtBanco.SelLength = Len(TxtBanco)
    TxtBanco.BackColor = &H80000016
End Sub
Private Sub TxtBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBanco_LostFocus()
    TxtBanco.BackColor = &H80000005
    If Len(TxtBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtBanco: Mascara: TxtBanco = MascRet
        TestaDuplo
        On Error Resume Next
        SQL = "SELECT * FROM CobBanco WHERE Codigo = " + AspTip + TxtBanco + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Banco Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtBanco.SetFocus
        End If
        Set TblCons = Nothing
        TestaDuplo
    End If
End Sub
Private Sub TxtAgencia_GotFocus()
    TxtAgencia.SelStart = 0
    TxtAgencia.SelLength = Len(TxtAgencia)
    TxtAgencia.BackColor = &H80000016
End Sub
Private Sub TxtAgencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAgencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAgencia_LostFocus()
    TxtAgencia.BackColor = &H80000005
    If Len(TxtAgencia) <> 0 Then
        MascTip = "#######": MascCpo = TxtAgencia: Mascara: TxtAgencia = MascRet
        TestaDuplo
    End If
End Sub
Private Sub TxtConta_GotFocus()
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta_LostFocus()
    TxtConta.BackColor = &H80000005
    If Len(TxtConta) <> 0 Then
        MascTip = "##########": MascCpo = TxtConta: Mascara: TxtConta = MascRet
        TestaDuplo
    End If
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtFicha_GotFocus()
    TxtFicha.SelStart = 0
    TxtFicha.SelLength = Len(TxtFicha)
    TxtFicha.BackColor = &H80000016
End Sub
Private Sub TxtFicha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFicha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFicha_LostFocus()
    TxtFicha.BackColor = &H80000005
    If TxtFicha <> "" Then
        MascTip = "######": MascCpo = TxtFicha: Mascara: TxtFicha = MascRet
        SQL = "SELECT Registro FROM CobDocCobr WHERE Ficha = " + AspTip + TxtFicha + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            SQL = "SELECT CnpjCpf,Nome FROM CobDoc WHERE Registro = " + AspTip + TblCons("Registro") + AspTip
            Set TblConsReg = AbreTabela.SqlSELECT(SQL)
            TxtCnpjCpf = TblConsReg("CnpjCpf")
            TxtNome = TblConsReg("Nome")
            Set TblConsReg = Nothing
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub TxtEntrada_GotFocus()
    If Opcao = "I" And (TxtEntrada = "" Or Val(TxtEntrada) = 0) Then
        TxtEntrada = CStr(TblWorkEmp("Data"))
    End If
    If TxtPagamento = "" Then
        TxtPagamento = CStr(TblWorkEmp("Data"))
    End If
    TxtEntrada.SelStart = 0
    TxtEntrada.SelLength = Len(TxtEntrada)
    TxtEntrada.BackColor = &H80000016
End Sub
Private Sub TxtEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEntrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEntrada_LostFocus()
    TxtEntrada.BackColor = &H80000005
    If Len(TxtEntrada) <> 0 Then
        Set Foco = Me.TxtEntrada
        MascTip = "##/##/####": MascCpo = TxtEntrada: Mascara: TxtEntrada = MascRet
        TxtEmissao = MascRet
        TxtVencimento = MascRet
    End If
    If TxtRegistro = "" Then
        TxtEntrada = ""
        TxtEmissao = ""
        TxtVencimento = ""
    End If
End Sub
Private Sub TxtEmissao_GotFocus()
    If Opcao = "I" And (TxtEmissao = "" Or Val(TxtEmissao) = 0) Then
        TxtEmissao = CStr(TblWorkEmp("Data"))
    End If
    TxtEmissao.SelStart = 0
    TxtEmissao.SelLength = Len(TxtEmissao)
    TxtEmissao.BackColor = &H80000016
End Sub
Private Sub TxtEmissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmissao_LostFocus()
    TxtEmissao.BackColor = &H80000005
    If Len(TxtEmissao) <> 0 Then
        Set Foco = Me.TxtEmissao
        MascTip = "##/##/####": MascCpo = TxtEmissao: Mascara: TxtEmissao = MascRet
    End If
End Sub
Private Sub TxtVencimento_GotFocus()
    If Opcao = "I" And (TxtVencimento = "" Or Val(TxtVencimento) = 0) Then
        TxtVencimento = CStr(TblWorkEmp("Data"))
    End If
    TxtVencimento.SelStart = 0
    TxtVencimento.SelLength = Len(TxtVencimento)
    TxtVencimento.BackColor = &H80000016
End Sub
Private Sub TxtVencimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVencimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVencimento_LostFocus()
    TxtVencimento.BackColor = &H80000005
    If Len(TxtVencimento) <> 0 Then
        Set Foco = Me.TxtVencimento
        MascTip = "##/##/####": MascCpo = TxtVencimento: Mascara: TxtVencimento = MascRet
    End If
End Sub
Private Sub TxtPagamento_GotFocus()
    If Opcao = "A" And (TxtPagamento = "" Or Val(TxtPagamento) = 0) Then
        TxtPagamento = CStr(TblWorkEmp("Data"))
    End If
    TxtPagamento.SelStart = 0
    TxtPagamento.SelLength = Len(TxtPagamento)
    TxtPagamento.BackColor = &H80000016
End Sub
Private Sub TxtPagamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPagamento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagamento_LostFocus()
    TxtPagamento.BackColor = &H80000005
    If Len(TxtPagamento) <> 0 Then
        Set Foco = Me.TxtPagamento
        MascTip = "##/##/####": MascCpo = TxtPagamento: Mascara: TxtPagamento = MascRet
    End If
End Sub
Private Sub TxtValor_GotFocus()
    TxtValor.SelStart = 0
    TxtValor.SelLength = Len(TxtValor)
    TxtValor.BackColor = &H80000016
End Sub
Private Sub TxtValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValor_LostFocus()
    TxtValor.BackColor = &H80000005
    If Len(TxtValor) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValor: Mascara: TxtValor = MascRet
    End If
End Sub
Private Sub TxtCheckout_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCheckout.SelStart = 0
    TxtCheckout.SelLength = Len(TxtCheckout)
    TxtCheckout.BackColor = &H80000016
End Sub
Private Sub TxtCheckout_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCheckout_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCheckout_LostFocus()
    TxtCheckout.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCheckout) <> 0 Then
        MascTip = "##": MascCpo = TxtCheckout: Mascara: TxtCheckout = MascRet
    End If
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
        Set Foco = Me.TxtCobrador
        FrmGridCobCobrador.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCobrador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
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
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCobrador.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAlinea_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAlinea.SelStart = 0
    TxtAlinea.SelLength = Len(TxtAlinea)
    TxtAlinea.BackColor = &H80000016
End Sub
Private Sub TxtAlinea_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAlinea = ""
        FocoPoint = True
        Set Foco = Me.TxtAlinea
        FrmGridCobAlinea.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAlinea_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtRegistro.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAlinea_LostFocus()
    TxtAlinea.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAlinea) <> 0 Then
        MascTip = "##": MascCpo = TxtAlinea: Mascara: TxtAlinea = MascRet
        DescricaoAlinea
    End If
End Sub
Private Sub DescricaoAlinea()
    On Error Resume Next
    SQL = "SELECT * FROM CobAlinea WHERE Codigo = " + AspTip + TxtAlinea + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAlineaDescricao.Caption = TblCons("Nome")
    Else
        LblAlineaDescricao.Caption = ""
        If TxtAlinea <> "" Then
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtAlinea.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDocBusca_GotFocus()
    TxtDocBusca.SelStart = 0
    TxtDocBusca.SelLength = Len(TxtDocBusca)
    TxtDocBusca.BackColor = &H80000016
    Gravar.Caption = "&Baixar"
End Sub
Private Sub TxtDocBusca_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDocBusca_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        TxtDocBusca.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        VerExistencia
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocBusca_LostFocus()
    If Len(TxtDocBusca) <> 0 Then
        VerExistencia
    End If
    TxtDocBusca.BackColor = &H80000005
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
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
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
            If TxtBanco <> "" Then
                 MsgBox "  BANCO NÃO CADASTRADO OU" + Chr(13) + "NÃO PERTENCE A ESTA EMPRESA", vbExclamation, "Atenção !!!"
                 TxtBancoFin.SetFocus
            End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub VerExistencia()
    If TxtDocBusca = "" Then Exit Sub
    MascTip = "########": MascCpo = TxtDocBusca: Mascara: TxtDocBusca = MascRet
    TxtEspecie = UCase("RC")
    TxtBanco = "000"
    TxtAgencia = "000000"
    TxtConta = "00000000"
    TxtCobrador = "00"
    TxtAlinea = "00"
    SQL = "SELECT Registro FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE Documento =" + AspTip + TxtDocBusca + AspTip + Chr(13)
    SQL = SQL + " AND Especie =" + MSqlStr(TxtEspecie) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "DOCUMENTO NÃO CADASTRADO", vbCritical, "Atenção !!!"
        Set TblCons = Nothing
        TxtDocBusca.SetFocus
    Else
        Ativa_Campos
        TxtRegistro = TblCons("Registro")
        TxtRegistro.SetFocus
        TxtDocBusca.Visible = False
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
