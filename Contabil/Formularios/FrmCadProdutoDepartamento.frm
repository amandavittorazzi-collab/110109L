VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadProdutoDepartamento 
   Caption         =   "Cadastro de Departamentos Fiscais de Produtos"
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
   Icon            =   "FrmCadProdutoDepartamento.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.ListBox Lista 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   2550
         Left            =   6300
         TabIndex        =   27
         Top             =   1170
         Width           =   4100
      End
      Begin VB.TextBox TxtTributacao 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1600
         MaxLength       =   2
         TabIndex        =   6
         Top             =   1920
         Width           =   300
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1600
         MaxLength       =   2
         TabIndex        =   2
         Top             =   1320
         Width           =   420
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   285
         Left            =   1600
         MaxLength       =   30
         TabIndex        =   4
         Top             =   1620
         Width           =   3600
      End
      Begin VB.TextBox TxtBasedecalculo 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1600
         MaxLength       =   11
         TabIndex        =   8
         Top             =   2250
         Width           =   1320
      End
      Begin VB.TextBox TxtAliquota 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1600
         MaxLength       =   11
         TabIndex        =   10
         Top             =   2550
         Width           =   1320
      End
      Begin VB.TextBox TxtIsentas 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1600
         MaxLength       =   11
         TabIndex        =   12
         Top             =   2850
         Width           =   1320
      End
      Begin VB.TextBox TxtOutras 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1600
         MaxLength       =   11
         TabIndex        =   14
         Top             =   3150
         Width           =   1320
      End
      Begin VB.TextBox TxtTotalizador 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1600
         MaxLength       =   2
         TabIndex        =   16
         Top             =   3450
         Width           =   420
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   17
         Top             =   5100
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   18
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoDepartamento.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   19
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoDepartamento.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   20
         Top             =   5160
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   688
         _Version        =   393216
         TickStyle       =   3
      End
      Begin Threed.SSCommand Proximo 
         Height          =   360
         Left            =   4020
         TabIndex        =   21
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoDepartamento.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   22
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoDepartamento.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   23
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadProdutoDepartamento.frx":2612
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   24
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   25
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10620
         Top             =   3840
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   10740
         Top             =   120
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   8
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoDepartamento.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoDepartamento.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoDepartamento.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoDepartamento.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoDepartamento.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoDepartamento.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoDepartamento.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoDepartamento.frx":49A0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "TABELAS DE TRIBUTAÇÃO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   258
         Left            =   6300
         TabIndex        =   28
         Top             =   900
         Width           =   4100
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Tributação :"
         Height          =   195
         Left            =   270
         TabIndex        =   5
         Top             =   1920
         Width           =   855
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Codigo :"
         Height          =   195
         Left            =   270
         TabIndex        =   1
         Top             =   1320
         Width           =   585
      End
      Begin VB.Label LblDescricao 
         AutoSize        =   -1  'True
         Caption         =   "&Descrição :"
         Height          =   195
         Left            =   270
         TabIndex        =   3
         Top             =   1620
         Width           =   810
      End
      Begin VB.Label LblBasedecalculo 
         AutoSize        =   -1  'True
         Caption         =   "&Base de Calculo :"
         Height          =   195
         Left            =   270
         TabIndex        =   7
         Top             =   2250
         Width           =   1245
      End
      Begin VB.Label LblAliquota 
         AutoSize        =   -1  'True
         Caption         =   "&Aliquota :"
         Height          =   195
         Left            =   270
         TabIndex        =   9
         Top             =   2550
         Width           =   660
      End
      Begin VB.Label LblIsentas 
         AutoSize        =   -1  'True
         Caption         =   "&Isentas :"
         Height          =   195
         Left            =   270
         TabIndex        =   11
         Top             =   2850
         Width           =   600
      End
      Begin VB.Label LblOutras 
         AutoSize        =   -1  'True
         Caption         =   "&Outras :"
         Height          =   195
         Left            =   270
         TabIndex        =   13
         Top             =   3150
         Width           =   555
      End
      Begin VB.Label LblTotalizador 
         AutoSize        =   -1  'True
         Caption         =   "&Totalizador :"
         Height          =   195
         Left            =   270
         TabIndex        =   15
         Top             =   3450
         Width           =   870
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   26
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
         NumButtons      =   9
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdExcluir"
            Object.ToolTipText     =   "Excluir"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdConsultar"
            Object.ToolTipText     =   "Consultar"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCadProdutoDepartamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblCadProdutoDepartamento As Recordset
Dim TblCadProdutoDepartamentoAux As Recordset
Dim Codigo As String
Private ToolTip As cTooltip
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    '****************************************************************************************************************************
    '********************************************* TOOLTIPMULTIPLAS LINHAS ******************************************************
    '****************************************************************************************************************************
    Dim ToolTipFont As New StdFont
    ToolTipFont.Name = "Courier New"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    Dim Ms As String
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 400                                                                            'IN PIXELS
        .VisibleTime = 10000                                                                       'IN MILLISECONDS,2000 = 2 SECONDS
        .DelayTime = 500                                                                           'IN MILLISECONDS
        '************************************************************************************************************************
        '***************************************** TxtIcms **********************************************************************
        '************************************************************************************************************************
        Ms = "Use a (8) e (9) somente se todas AS empresas da rede  for ME e/ou EPP." + vbCrLf + vbCrLf
        Ms = Ms + "Caso contrario informar no Cadastro de Empresa do Livro Fiscal na" + vbCrLf
        Ms = Ms + "ABA  Dados  o Tipo e a Aliquota Padrão Correspondente ..."
        .AddControl TxtTributacao, Ms
    End With
    '****************************************************************************************************************************
    'ToolTip.Destroy - NO FORM UNLOAD
    '****************************************************************************************************************************
    Lista.Clear
    Lista.AddItem ("[1] - 18 %")
    Lista.AddItem ("[2] -  7 %")
    Lista.AddItem ("[3] - 12 %")
    Lista.AddItem ("[4] - 25 %")
    Lista.AddItem ("[5] - Não Tributado")
    Lista.AddItem ("[6] - Isento")
    Lista.AddItem ("[7] - Substituição Tributária")
    Lista.AddItem ("[8] - ME/EPP - 2,16 %")
    Lista.AddItem ("[9] - ME/EPP - 3,10 %")
    Lista.AddItem ("[R] - Reduzida (12% c/Red 30% - 8,40%) - Artigo 17")
    Lista.AddItem ("[S] - Outras - Serviço")
    Lista.AddItem ("[G] - Garantido Integral")
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
   MDIForm1.StatusBar1.Panels(1) = Me.Caption
   MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptCodigo.Visible = False
    OptNome.Visible = False
    OptCodigo.Value = False
    OptNome.Value = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtDescricao.Enabled = True
    TxtBasedecalculo.Enabled = True
    TxtAliquota.Enabled = True
    TxtIsentas.Enabled = True
    TxtOutras.Enabled = True
    TxtTotalizador.Enabled = True
    TxtTributacao.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtDescricao.Enabled = False
    TxtBasedecalculo.Enabled = False
    TxtAliquota.Enabled = False
    TxtIsentas.Enabled = False
    TxtOutras.Enabled = False
    TxtTotalizador.Enabled = False
    TxtTributacao.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadProdutoDepartamento WHERE Codigo = " + AspTip + TblCadProdutoDepartamento("Codigo") + AspTip
    SQLExecutar SQL
    Set TblCadProdutoDepartamentoAux = Comando.Execute
    If Not (IsNull(TblCadProdutoDepartamentoAux("Codigo"))) Then TxtCodigo = Trim(TblCadProdutoDepartamentoAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCadProdutoDepartamentoAux("Descricao"))) Then TxtDescricao = Trim(TblCadProdutoDepartamentoAux("Descricao")) Else TxtDescricao = ""
    If Not (IsNull(TblCadProdutoDepartamentoAux("Basedecalculo"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoDepartamentoAux("Basedecalculo"): Mascara: TxtBasedecalculo = MascRet
    If Not (IsNull(TblCadProdutoDepartamentoAux("Aliquota"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoDepartamentoAux("Aliquota"): Mascara: TxtAliquota = MascRet
    If Not (IsNull(TblCadProdutoDepartamentoAux("Isentas"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoDepartamentoAux("Isentas"): Mascara: TxtIsentas = MascRet
    If Not (IsNull(TblCadProdutoDepartamentoAux("Outras"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoDepartamentoAux("Outras"): Mascara: TxtOutras = MascRet
    If Not (IsNull(TblCadProdutoDepartamentoAux("Totalizador"))) Then TxtTotalizador = Trim(TblCadProdutoDepartamentoAux("Totalizador")) Else TxtTotalizador = ""
    If Not (IsNull(TblCadProdutoDepartamentoAux("Tributacao"))) Then TxtTributacao = Trim(TblCadProdutoDepartamentoAux("Tributacao")) Else TxtTributacao = ""
    Codigo = TxtCodigo
End Sub
Private Sub Gravar_Tabela()
   Dim Mult As Boolean
   Dim CpoTmp(99) As String
   Dim CpoDad As String
   Dim CpoMas(99) As String
   Dim CpoTxt(99) As String
   Dim CpoOk As Boolean
   NCpo = 0
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "##"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Descricao": CpoTxt(NCpo) = TxtDescricao: CpoMas(NCpo) = "A30"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Basedecalculo": CpoTxt(NCpo) = TxtBasedecalculo: CpoMas(NCpo) = "999999#.###"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Aliquota": CpoTxt(NCpo) = TxtAliquota: CpoMas(NCpo) = "999999#.###"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Isentas": CpoTxt(NCpo) = TxtIsentas: CpoMas(NCpo) = "999999#.###"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Outras": CpoTxt(NCpo) = TxtOutras: CpoMas(NCpo) = "999999#.###"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Totalizador": CpoTxt(NCpo) = TxtTotalizador: CpoMas(NCpo) = "##"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Tributacao": CpoTxt(NCpo) = TxtTributacao: CpoMas(NCpo) = "A1"
   If Opcao = "E" Then
       Screen.MousePointer = vbHourglass
       SQL = " DELETE FROM CadProdutoDepartamento WHERE Codigo = " + MSqlStr(TxtCodigo)
       SQLExecutar (SQL)
       Comando.Execute
       Screen.MousePointer = 0
       Exit Sub
   End If
   If Opcao = "I" Then
       Screen.MousePointer = vbHourglass
       '*********************** MULTIUSUARIO ***************************
       SQL = " SELECT Max(Codigo) FROM CadProdutoDepartamento"
       SQLExecutar SQL
       Set TblCons = Comando.Execute
       MaxCodigo = 0
       If Not (TblCons.EOF) Then MaxCodigo = TblCons(0)
       Set TblCons = Nothing
       '****************************************************************
       Mult = False
10     SQL = " SELECT * FROM CadProdutoDepartamento WHERE Codigo = " + MSqlStr(TxtCodigo)
       SQLExecutar SQL
       Set TblCons = Comando.Execute
       If Not (TblCons.EOF) Then
           Set TblCons = Nothing
           Mult = True
           If MVal(TxtCodigo) < Val(MaxCodigo) Then TxtCodigo = MaxCodigo
           TxtCodigo = CStr(Val(TxtCodigo) + 1)
           MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
           CpoTxt(1) = TxtCodigo
           GoTo 10
       End If
       Set TblCons = Nothing
       SQL = " INSERT INTO CadProdutoDepartamento(" + Chr(13)
       CpoOk = False
       For A = 1 To NCpo
           If Trim(CpoTxt(A)) <> "" Then
               If CpoOk = True Then SQL = SQL + " , " + Chr(13)
               CpoOk = True
               SQL = SQL + CpoTmp(A)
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
                   CpoDad = MSqlStr(Trim(MascRet))
                   SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                   CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                   CpoDad = MSqlStr(CpoTxt(A))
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
       SQLExecutar (SQL)
       Comando.Execute
       Screen.MousePointer = 0
       If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
       Exit Sub
   End If
   If Opcao <> "I" Then
       Screen.MousePointer = vbHourglass
       SQL = "UPDATE CadProdutoDepartamento SET " + Chr(13)
       For A = 1 To NCpo
           If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                   MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                   CpoDad = MSqlStr(MascRet)
                End If
                If Left(CpoMas(A), 1) = "A" Then
                   CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                   CpoDad = MSqlStr(Trim(CpoTxt(A)))
                End If
                If CpoMas(A) = "##/##/####" Then
                   MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                   CpoDad = MascRetSql
                End If
                If A <> NCpo Then
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad + " ," + Chr(13)
                Else
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad
                End If
           Else
                If A <> NCpo Then
                     SQL = SQL + CpoTmp(A) + " = NULL , " + Chr(13)
                Else
                     SQL = SQL + CpoTmp(A) + " = NULL"
                End If
           End If
       Next A
       SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
       SQLExecutar (SQL)
       Comando.Execute
       Screen.MousePointer = 0
   End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtDescricao = ""
    TxtBasedecalculo = ""
    TxtAliquota = ""
    TxtIsentas = ""
    TxtOutras = ""
    TxtTotalizador = ""
    TxtTributacao = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtDescricao = "" Then TxtDescricao.SetFocus: Exit Sub
    If TxtBasedecalculo = "" Then TxtBasedecalculo.SetFocus: Exit Sub
    If TxtAliquota = "" Then TxtAliquota.SetFocus: Exit Sub
    If TxtIsentas = "" Then TxtIsentas.SetFocus: Exit Sub
    If TxtOutras = "" Then TxtOutras.SetFocus: Exit Sub
    If TxtTotalizador = "" Then TxtTotalizador.SetFocus: Exit Sub
    If TxtTributacao = "" Then TxtTributacao.SetFocus: Exit Sub
    If Opcao <> "C" Then
       Gravar.Enabled = True
       Gravar.SetFocus
    End If
End Sub

Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
   If Button.Key = "CmdIncluir" Then
       Opcao = "I"
       Desativa_Botao
       Gravar.Caption = "&Incluir"
       Gravar.Enabled = False
       Ativa_Campos
       Limpa_Campos
       TxtCodigo.SetFocus
   End If
   If Button.Key = "CmdExcluir" Then
       Opcao = "E"
       Desativa_Botao
       Gravar.Caption = "&Excluir"
       Gravar.Enabled = False
       Ativa_Campos
       Limpa_Campos
       TxtCodigo.SetFocus
   End If
   If Button.Key = "CmdAlterar" Then
       Opcao = "A"
       Desativa_Botao
       Gravar.Caption = "&Alterar"
       Gravar.Enabled = False
       Ativa_Campos
       Limpa_Campos
       TxtCodigo.SetFocus
   End If
   If Button.Key = "CmdVerificar" Then
       Opcao = "V"
       Desativa_Botao
       Gravar.Caption = "&Ok"
       Gravar.Enabled = False
       Ativa_Campos
       Limpa_Campos
       TxtCodigo.SetFocus
   End If
   If Button.Key = "CmdConsultar" Then
       CmdAtualizar.Visible = True
       Opcao = "C"
       Desativa_Botao
       Gravar.Visible = False
       Primeiro.Visible = True
       Anterior.Visible = True
       Proximo.Visible = True
       Ultimo.Visible = True
       OptCodigo.Visible = True
       OptNome.Visible = True
       Navega.Visible = True
       OptCodigo.SetFocus
   End If
   If Button.Key = "CmdListar" Then
      Screen.MousePointer = vbHourglass
      Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
      Imprimir.ReportFileName = CaminhoRelatorio + "CadProdutoDepartamento.Rpt"
      If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
      Imprimir.WindowTitle = "Relatório de Cadastro de CadProdutoDepartamento"
      Imprimir.Action = 1
      Screen.MousePointer = 0
   End If
   If Button.Key = "CmdGrid" Then
       FrmGridCadProdutoDepartamento.Show
   End If
   If Button.Key = "CmdSair" Then
       Unload Me
   End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
         If Codigo <> TxtCodigo Then
             SQL = " SELECT Codigo FROM CadProdutoDepartamento Where Codigo = " + MSqlStr(TxtCodigo)
             SQLExecutar (SQL)
             Set TblCadProdutoDepartamento = Comando.Execute
             If Not (TblCadProdutoDepartamento.EOF) Then
               MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
               TxtCodigo.SetFocus
               Exit Sub
             End If
             Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
             If Msg = vbNo Then
               Proximo.SetFocus
               Exit Sub
             End If
         End If
         Gravar_Tabela
    End If
    OptCodigo_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    Limpa_Campos
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCadProdutoDepartamento.MoveFirst
    Ler_Tabela
    NavegaPosicao
End Sub
Private Sub Primeiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Anterior_Click()
    On Error Resume Next
    If TblCadProdutoDepartamento.BOF Then Exit Sub
    TblCadProdutoDepartamento.MovePrevious
    If TblCadProdutoDepartamento.BOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao
End Sub
Private Sub Anterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Proximo_Click()
    On Error Resume Next
    If TblCadProdutoDepartamento.EOF Then Exit Sub
    TblCadProdutoDepartamento.MoveNext
    If TblCadProdutoDepartamento.EOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao
End Sub
Private Sub Proximo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Ultimo_Click()
    On Error Resume Next
    TblCadProdutoDepartamento.MoveLast
    Ler_Tabela
    NavegaPosicao
End Sub
Private Sub Ultimo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub NavegaPosicao()
    On Error Resume Next
    Navega.SelStart = TblCadProdutoDepartamento.AbsolutePosition
End Sub
Private Sub Navega_Change()
    NavegaPosicao
End Sub
Private Sub Navega_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Navega_Scroll()
    TblCadProdutoDepartamento.MoveFirst
    TblCadProdutoDepartamento.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
   Screen.MousePointer = vbHourglass
   On Error Resume Next
   Navega.Min = 1
   SQL = " SELECT Count(*) FROM CadProdutoDepartamento"
   SQLExecutar (SQL)
   Set TblCons = Comando.Execute
   If Not IsNull(TblCons(0)) Then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End If
   Set TblCons = Nothing
   '-----------------------------------------------------------------------------------------
   SQL = " SELECT Codigo FROM CadProdutoDepartamento ORDER BY Codigo"
   SQLExecutar (SQL)
   Set TblCadProdutoDepartamento = Comando.Execute
   TblCadProdutoDepartamento.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
   Proximo.SetFocus
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNome_Click()
   Screen.MousePointer = vbHourglass
   On Error Resume Next
   Navega.Min = 1
   SQL = " SELECT Count(*) FROM CadProdutoDepartamento"
   SQLExecutar (SQL)
   Set TblCons = Comando.Execute
   If Not IsNull(TblCons(0)) Then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End If
   Set TblCons = Nothing
   '-----------------------------------------------------------------------------------------
   SQL = " SELECT Codigo FROM CadProdutoDepartamento ORDER BY Nome"
   SQLExecutar (SQL)
   Set TblCadProdutoDepartamento = Comando.Execute
   TblCadProdutoDepartamento.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
   Proximo.SetFocus
End Sub
Private Sub OptNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    If Opcao = "I" Then
        SQL = " SELECT Max(CadProdutoDepartamento.Codigo) AS Codigo FROM CadProdutoDepartamento"
        SQLExecutar SQL
        Set TblCadProdutoDepartamento = Comando.Execute
        If IsNull(TblCadProdutoDepartamento("Codigo")) Then
           TxtCodigo = "1"
        Else
           TxtCodigo = CStr(Val(TblCadProdutoDepartamento("Codigo")) + 1)
        End If
        MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    End If
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
       TxtCodigo = ""
       FocoPoint = True
       Set Foco = Me.TxtCodigo
       FrmGridCadProdutoDepartamento.Show
   End If
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
           Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtCodigo = "" Then Exit Sub
    MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    SQL = " SELECT Codigo FROM CadProdutoDepartamento Where Codigo = " + MSqlStr(TxtCodigo)
    SQLExecutar (SQL)
    Set TblCadProdutoDepartamento = Comando.Execute
    If Not (TblCadProdutoDepartamento.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
            Limpa_Campos
            TxtCodigo.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
           Ler_Tabela
           Gravar.Enabled = True
           Gravar.SetFocus
           Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtDescricao_GotFocus()
    TxtDescricao.SelStart = 0
    TxtDescricao.SelLength = Len(TxtDescricao)
    TxtDescricao.BackColor = &H80000016
End Sub
Private Sub TxtDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
End Sub
Private Sub TxtBasedecalculo_GotFocus()
    TxtBasedecalculo.SelStart = 0
    TxtBasedecalculo.SelLength = Len(TxtBasedecalculo)
    TxtBasedecalculo.BackColor = &H80000016
End Sub
Private Sub TxtBasedecalculo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBasedecalculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBasedecalculo_LostFocus()
    TxtBasedecalculo.BackColor = &H80000005
    If Len(TxtBasedecalculo) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtBasedecalculo: Mascara: TxtBasedecalculo = MascRet
    End If
End Sub
Private Sub TxtAliquota_GotFocus()
    TxtAliquota.SelStart = 0
    TxtAliquota.SelLength = Len(TxtAliquota)
    TxtAliquota.BackColor = &H80000016
End Sub
Private Sub TxtAliquota_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAliquota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAliquota_LostFocus()
    TxtAliquota.BackColor = &H80000005
    If Len(TxtAliquota) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtAliquota: Mascara: TxtAliquota = MascRet
    End If
End Sub
Private Sub TxtIsentas_GotFocus()
    TxtIsentas.SelStart = 0
    TxtIsentas.SelLength = Len(TxtIsentas)
    TxtIsentas.BackColor = &H80000016
End Sub
Private Sub TxtIsentas_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIsentas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIsentas_LostFocus()
    TxtIsentas.BackColor = &H80000005
    If Len(TxtIsentas) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtIsentas: Mascara: TxtIsentas = MascRet
    End If
End Sub
Private Sub TxtOutras_GotFocus()
    TxtOutras.SelStart = 0
    TxtOutras.SelLength = Len(TxtOutras)
    TxtOutras.BackColor = &H80000016
End Sub
Private Sub TxtOutras_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOutras_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutras_LostFocus()
    TxtOutras.BackColor = &H80000005
    If Len(TxtOutras) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtOutras: Mascara: TxtOutras = MascRet
    End If
End Sub
Private Sub TxtTotalizador_GotFocus()
    TxtTotalizador.SelStart = 0
    TxtTotalizador.SelLength = Len(TxtTotalizador)
    TxtTotalizador.BackColor = &H80000016
End Sub
Private Sub TxtTotalizador_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTotalizador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotalizador_LostFocus()
    TxtTotalizador.BackColor = &H80000005
    If Len(TxtTotalizador) <> 0 Then
        MascTip = "##": MascCpo = TxtTotalizador: Mascara: TxtTotalizador = MascRet
    End If
End Sub
Private Sub TxtTributacao_GotFocus()
    TxtTributacao.SelStart = 0
    TxtTributacao.SelLength = Len(TxtTributacao)
    TxtTributacao.BackColor = &H80000016
End Sub
Private Sub TxtTributacao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTributacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("R") Or KeyAscii = Asc("S") Or KeyAscii = Asc("G") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTributacao_LostFocus()
    TxtTributacao.BackColor = &H80000005
    If TxtTributacao = "" Then Exit Sub
    If TxtTributacao >= "1" And TxtTributacao <= "9" Then Exit Sub
    If TxtTributacao = "R" Or TxtTributacao = "S" Then Exit Sub
    TxtTributacao.SetFocus
End Sub
Private Sub Form_Unload(Cancel As Integer)
   '****************************************************************************************************************************
     ToolTip.Destroy
    '****************************************************************************************************************************
End Sub

