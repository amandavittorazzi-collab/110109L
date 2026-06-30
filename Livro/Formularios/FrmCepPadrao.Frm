VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCepPadrao 
   Caption         =   "Cadastro de Cep Padrão (CIDADES)"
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
   Icon            =   "FrmCepPadrao.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   60
      TabIndex        =   12
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtComplemento 
         Height          =   675
         Left            =   1600
         MaxLength       =   65
         MultiLine       =   -1  'True
         TabIndex        =   14
         Top             =   3100
         Width           =   7635
      End
      Begin VB.TextBox TxtBairroFin 
         Height          =   315
         Left            =   1600
         MaxLength       =   65
         TabIndex        =   9
         Top             =   2400
         Width           =   7635
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1600
         MaxLength       =   8
         TabIndex        =   1
         Top             =   1000
         Width           =   1023
      End
      Begin VB.TextBox TxtNome 
         Height          =   315
         Left            =   1600
         MaxLength       =   45
         TabIndex        =   3
         Top             =   1350
         Width           =   5315
      End
      Begin VB.TextBox TxtEndereco 
         Height          =   315
         Left            =   1600
         MaxLength       =   65
         TabIndex        =   5
         Top             =   1700
         Width           =   7635
      End
      Begin VB.TextBox TxtBairro 
         Height          =   315
         Left            =   1600
         MaxLength       =   65
         TabIndex        =   7
         Top             =   2050
         Width           =   7635
      End
      Begin VB.TextBox TxtUf 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1600
         MaxLength       =   2
         TabIndex        =   11
         Top             =   2750
         Width           =   470
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   15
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
         TabIndex        =   16
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCepPadrao.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   17
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCepPadrao.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   18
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
         TabIndex        =   19
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCepPadrao.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   20
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCepPadrao.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   21
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCepPadrao.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   22
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   23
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
         WindowShowSearchBtn=   -1  'True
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
            NumListImages   =   10
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":46FC
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCepPadrao.frx":4A20
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Complemento"
         Height          =   210
         Left            =   240
         TabIndex        =   13
         Top             =   3100
         Width           =   960
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Bairro Final:"
         Height          =   210
         Left            =   240
         TabIndex        =   8
         Top             =   2400
         Width           =   855
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "C&odigo :"
         Height          =   210
         Left            =   240
         TabIndex        =   0
         Top             =   1000
         Width           =   585
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome da Cidade :"
         Height          =   210
         Left            =   240
         TabIndex        =   2
         Top             =   1350
         Width           =   1260
      End
      Begin VB.Label LblEndereco 
         AutoSize        =   -1  'True
         Caption         =   "En&dereco :"
         Height          =   210
         Left            =   240
         TabIndex        =   4
         Top             =   1700
         Width           =   780
      End
      Begin VB.Label LblBairro 
         AutoSize        =   -1  'True
         Caption         =   "&Bairro :"
         Height          =   210
         Left            =   240
         TabIndex        =   6
         Top             =   2050
         Width           =   525
      End
      Begin VB.Label LblUf 
         AutoSize        =   -1  'True
         Caption         =   "&Uf :"
         Height          =   210
         Left            =   240
         TabIndex        =   10
         Top             =   2750
         Width           =   255
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   24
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
         NumButtons      =   12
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
            Key             =   "CmdAcento"
            Object.ToolTipText     =   "Ajustar Acentos"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSincronismo"
            Object.ToolTipText     =   "Sincronismo de Tabelas"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCepPadrao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String

Dim TblCepPadrao As Recordset
Dim TblCepPadraoAux As Recordset
Dim Codigo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Cep Padrão"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Cep Padrão"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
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
    Limpa_Campos
    Desativa_Campos
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Formulario = UCase("CepPadrao")
    Dim Botao(20)
    Dim BotaoOk(20)
    Dim BotaoMax
    Botao(1) = "Inclusão":           BotaoOk(1) = 1
    Botao(2) = "Exclusão":           BotaoOk(2) = 2
    Botao(3) = "Alteração":          BotaoOk(3) = 3
    Botao(4) = "Verificar":          BotaoOk(4) = 4
    Botao(5) = "Consultar":          BotaoOk(5) = 5
    Botao(6) = "Grid de Consulta":   BotaoOk(6) = 6
    Botao(7) = "Listagens":          BotaoOk(7) = 7
    Botao(8) = "Acentos":            BotaoOk(8) = 9
    Botao(9) = "Sincronismo":        BotaoOk(9) = 10
    '****************************************************************************************************************************
    BotaoMax = "09"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Formulario + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + AspTip + BotaoMax + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuBotao WHERE Programa= " + AspTip + Formulario + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + Formulario + "." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Formulario + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(BotaoMax)
            SQL = " INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + AspTip + Formulario + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + MSqlStr(Left(String(Val(BotaoMax), "X") + Space(20), 20))
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + Formulario + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + Formulario + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(Botoes)
            TlbOpcoes.Buttons(BotaoOk(A)).Visible = True
        Next A
    Else
        For A = 1 To Val(BotaoMax)
            TlbOpcoes.Buttons(BotaoOk(A)).Enabled = True
            If Mid(TblCons("BotaoAcesso"), A, 1) <> "X" Then
                TlbOpcoes.Buttons(BotaoOk(A)).Visible = False
            Else
                TlbOpcoes.Buttons(BotaoOk(A)).Visible = True
            End If
        Next A
    End If
    TlbOpcoes.Buttons(A + 2).Enabled = True
    '****************************************************************************************************************************
    Set TblCons = Nothing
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
    TlbOpcoes.Buttons(10).Enabled = False
    TlbOpcoes.Buttons(12).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtNome.Enabled = True
    TxtEndereco.Enabled = True
    TxtBairro.Enabled = True
    TxtBairroFin.Enabled = True
    TxtUf.Enabled = True
    TxtComplemento.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtEndereco.Enabled = False
    TxtBairro.Enabled = False
    TxtBairroFin.Enabled = False
    TxtUf.Enabled = False
    TxtComplemento.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    SQL = " SELECT * FROM CepPadrao WHERE Codigo = " + AspTip + TblCepPadrao("Codigo") + AspTip
    Set TblCepPadraoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCepPadraoAux("Codigo"))) Then TxtCodigo = TblCepPadraoAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCepPadraoAux("Nome"))) Then TxtNome = TblCepPadraoAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCepPadraoAux("Endereco"))) Then TxtEndereco = TblCepPadraoAux("Endereco") Else TxtEndereco = ""
    If Not (IsNull(TblCepPadraoAux("Bairro"))) Then TxtBairro = TblCepPadraoAux("Bairro") Else TxtBairro = ""
    If Not (IsNull(TblCepPadraoAux("BairroFin"))) Then TxtBairroFin = TblCepPadraoAux("BairroFin") Else TxtBairroFin = ""
    If Not (IsNull(TblCepPadraoAux("Uf"))) Then TxtUf = TblCepPadraoAux("Uf") Else TxtUf = ""
    If Not (IsNull(TblCepPadraoAux("Complemento"))) Then TxtComplemento = TblCepPadraoAux("Complemento") Else TxtComplemento = ""
    Codigo = TxtCodigo
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    If Opcao = "I" Then
        '***************************************** MULTIUSUARIO *****************************************************************
        On Error GoTo 10
        IncOk = 0
10
        SQL = " SELECT * FROM CepPadrao WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "########": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            IncOk = 1
            GoTo 10
        End If
        Set TblCons = Nothing
        ItemOk = 0
        SQL = " INSERT INTO CepPadrao("
        If TxtCodigo <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Codigo": ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Nome": ItemOk = 1
        End If
        If TxtEndereco <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Endereco": ItemOk = 1
        End If
        If TxtBairro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Bairro": ItemOk = 1
        End If
        If TxtBairroFin <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "BairroFin": ItemOk = 1
        End If
        If TxtUf <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Uf": ItemOk = 1
        End If
        If TxtComplemento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + "Complemento": ItemOk = 1
        End If
        SQL = SQL + ") "
        SQL = SQL + " VALUES( "
        ItemOk = 0
        If TxtCodigo <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + MSqlStr(TxtCodigo): ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + AspTip + TxtNome + AspTip: ItemOk = 1
        End If
        If TxtEndereco <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + AspTip + TxtEndereco + AspTip: ItemOk = 1
        End If
        If TxtBairro <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + AspTip + TxtBairro + AspTip: ItemOk = 1
        End If
        If TxtBairroFin <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + AspTip + TxtBairroFin + AspTip: ItemOk = 1
        End If
        If TxtUf <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + AspTip + TxtUf + AspTip: ItemOk = 1
        End If
        If TxtComplemento <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", " + Chr(13)
            SQL = SQL + AspTip + TxtComplemento + AspTip: ItemOk = 1
        End If
        SQL = SQL + ") "
        AbreTabela.SqlSELECT (SQL)
        '***************************************** MULTIUSUARIO *****************************************************************
        If IncOk = 1 Then
            MsgBox "Código Mudado ...", vbExclamation, "Atenção !!!"
        End If
        On Error GoTo 0
    End If
    If Opcao = "E" Then
        SQL = " DELETE CepPadrao WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
    End If
    If Opcao = "A" Or Opcao = "C" Then
        SQL = "UPDATE CepPadrao SET "
        If TxtCodigo <> "" Then
            SQL = SQL + "Codigo = " + MSqlStr(TxtCodigo) + ", " + Chr(13)
        Else
            SQL = SQL + "Codigo = NULL " + ", " + Chr(13)
        End If
        If TxtNome <> "" Then
            SQL = SQL + "Nome = " + AspTip + TxtNome + AspTip + ", " + Chr(13)
        Else
            SQL = SQL + "Nome = NULL " + ", " + Chr(13)
        End If
        If TxtEndereco <> "" Then
            SQL = SQL + "Endereco = " + AspTip + TxtEndereco + AspTip + ", " + Chr(13)
        Else
            SQL = SQL + "Endereco = NULL " + ", " + Chr(13)
        End If
        If TxtBairro <> "" Then
            SQL = SQL + "Bairro = " + AspTip + TxtBairro + AspTip + ", " + Chr(13)
        Else
            SQL = SQL + "Bairro = NULL " + ", " + Chr(13)
        End If
        If TxtBairroFin <> "" Then
            SQL = SQL + "BairroFin = " + AspTip + TxtBairroFin + AspTip + ", " + Chr(13)
        Else
            SQL = SQL + "BairroFin = NULL " + ", " + Chr(13)
        End If
        If TxtUf <> "" Then
            SQL = SQL + "Uf = " + AspTip + TxtUf + AspTip + ", " + Chr(13)
        Else
            SQL = SQL + "Uf = NULL " + ", " + Chr(13)
        End If
        If TxtComplemento <> "" Then
            SQL = SQL + "Complemento = " + AspTip + TxtComplemento + AspTip + ""
        Else
            SQL = SQL + "Complemento = NULL " + ""
        End If
        SQL = SQL + " WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        On Error GoTo 1000
        On Error GoTo 0
    End If
    Screen.MousePointer = 0
    Exit Sub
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
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtNome = ""
    TxtEndereco = ""
    TxtBairro = ""
    TxtBairroFin = ""
    TxtUf = ""
    TxtComplemento = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    'If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
    'If TxtBairro = "" Then TxtBairro.SetFocus: Exit Sub
    'If TxtBairroFin = "" Then TxtBairroFin.SetFocus: Exit Sub
    If TxtUf = "" Then TxtUf.SetFocus: Exit Sub
    'If TxtComplemento = "" Then TxtComplemento.SetFocus: Exit Sub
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
        FrmGridCepPadrao.Show
        Exit Sub
        On Error Resume Next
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
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = " SELECT Count(*) FROM CepPadrao"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCons(0)
        SQL = " SELECT Codigo FROM CepPadrao ORDER BY Codigo"
        Set TblCepPadrao = AbreTabela.SqlSELECT(SQL)
        TblCepPadrao.MoveFirst
        Screen.MousePointer = 0
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CepPadrao.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CepPadrao"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCepPadrao.Show
    End If
    If Button.Key = "CmdAcento" Then
        AjustarAcento
    End If
    If Button.Key = "CmdSincronismo" Then
        SincronizarCep
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CepPadrao WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCepPadrao = AbreTabela.SqlSELECT(SQL)
            If Not (TblCepPadrao.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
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
    TblCepPadrao.MoveFirst
    Ler_Tabela
    Navega.Value = 0
End Sub
Private Sub Primeiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Anterior_Click()
    If TblCepPadrao.BOF Then Exit Sub
    TblCepPadrao.MovePrevious
    If TblCepPadrao.BOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao -1
End Sub
Private Sub Anterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Proximo_Click()
    If TblCepPadrao.EOF Then Exit Sub
    TblCepPadrao.MoveNext
    If TblCepPadrao.EOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao 1
End Sub
Private Sub Proximo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Ultimo_Click()
    TblCepPadrao.MoveLast
    Ler_Tabela
    Navega.Value = Navega.Max
End Sub
Private Sub Ultimo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub NavegaPosicao(Optional Valor As Integer = 0)
    If Navega.Value + Valor >= 0 Or Navega.Value + Valor <= Navega.Max Then
        Navega.SelStart = Navega.Value + Valor
    End If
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
    TblCepPadrao.MoveFirst
    TblCepPadrao.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CepPadrao ORDER BY Codigo"
    Set TblCepPadrao = AbreTabela.SqlSELECT(SQL)
    TblCepPadrao.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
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
    SQL = " SELECT Codigo FROM CepPadrao ORDER BY Nome"
    Set TblCepPadrao = AbreTabela.SqlSELECT(SQL)
    TblCepPadrao.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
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
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = FrmCepPadrao.TxtCodigo
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If TxtCodigo = "" Then Exit Sub
    MascTip = "########": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    SQL = " SELECT Codigo FROM CepPadrao WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCepPadrao = AbreTabela.SqlSELECT(SQL)
    If Not (TblCepPadrao.EOF) Then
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
            MsgBox "Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtEndereco_GotFocus()
    TxtEndereco.SelStart = 0
    TxtEndereco.SelLength = Len(TxtEndereco)
    TxtEndereco.BackColor = &H80000016
End Sub
Private Sub TxtEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEndereco_LostFocus()
    TxtEndereco.BackColor = &H80000005
End Sub
Private Sub TxtBairro_GotFocus()
    TxtBairro.SelStart = 0
    TxtBairro.SelLength = Len(TxtBairro)
    TxtBairro.BackColor = &H80000016
End Sub
Private Sub TxtBairro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBairro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtBairroFin_GotFocus()
    TxtBairroFin.SelStart = 0
    TxtBairroFin.SelLength = Len(TxtBairroFin)
    TxtBairroFin.BackColor = &H80000016
End Sub
Private Sub TxtBairroFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBairroFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtBairroFin_LostFocus()
    TxtBairroFin.BackColor = &H80000005
End Sub
Private Sub TxtUf_GotFocus()
    TxtUf.SelStart = 0
    TxtUf.SelLength = Len(TxtUf)
    TxtUf.BackColor = &H80000016
End Sub
Private Sub TxtUF_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUF_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtUF_LostFocus()
    TxtUf.BackColor = &H80000005
    If Len(TxtUf) <> 0 Then
        If TxtUf = "PA" Then Exit Sub
        If TxtUf = "AM" Then Exit Sub
        If TxtUf = "AC" Then Exit Sub
        If TxtUf = "AP" Then Exit Sub
        If TxtUf = "RR" Then Exit Sub
        If TxtUf = "RO" Then Exit Sub
        If TxtUf = "TO" Then Exit Sub
        If TxtUf = "AL" Then Exit Sub
        If TxtUf = "PE" Then Exit Sub
        If TxtUf = "PB" Then Exit Sub
        If TxtUf = "RN" Then Exit Sub
        If TxtUf = "CE" Then Exit Sub
        If TxtUf = "PI" Then Exit Sub
        If TxtUf = "MA" Then Exit Sub
        If TxtUf = "SE" Then Exit Sub
        If TxtUf = "BA" Then Exit Sub
        If TxtUf = "FN" Then Exit Sub
        If TxtUf = "MG" Then Exit Sub
        If TxtUf = "ES" Then Exit Sub
        If TxtUf = "RJ" Then Exit Sub
        If TxtUf = "SP" Then Exit Sub
        If TxtUf = "GO" Then Exit Sub
        If TxtUf = "MT" Then Exit Sub
        If TxtUf = "SC" Then Exit Sub
        If TxtUf = "DF" Then Exit Sub
        If TxtUf = "MS" Then Exit Sub
        If TxtUf = "RS" Then Exit Sub
        If TxtUf = "PR" Then Exit Sub
        If TxtUf = "EX" Then Exit Sub
        TxtUf.SetFocus
    End If
End Sub
Private Sub TxtComplemento_GotFocus()
    TxtComplemento.SelStart = 0
    TxtComplemento.SelLength = Len(TxtComplemento)
    TxtComplemento.BackColor = &H80000016
End Sub
Private Sub TxtComplemento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtComplemento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtComplemento_LostFocus()
    TxtComplemento.BackColor = &H80000005
End Sub
Private Sub SincronizarCep()
    Msg = MsgBox("Deseja Sincronizar os Cep a Tabela de Cep Padrão ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        Msg = MsgBox("Sincronizará somente campos nulos ou brancos ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbYes Then
            Brancos = True
        Else
            Brancos = False
        End If
        Screen.MousePointer = vbHourglass
        Titulo = FrmCepPadrao.Caption
        SQL = " SELECT * FROM Cep Order By Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            CepPadrao = TblCons("Codigo")
            SQL = " SELECT * FROM CepPadrao WHERE Codigo = " + AspTip + CepPadrao + AspTip
            Set TblConsCepPadrao = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCepPadrao.EOF) Then
                SQL = "UPDATE Cep SET "
                '****************************************************************************************************************
                Ok = False
                If Brancos = False Then Ok = True
                If Brancos = True And IsNull(TblCons("Nome")) Then Ok = True
                If Not IsNull(TblCons("Nome")) Then
                    If Trim(TblCons("Nome")) = "" Then Ok = True
                End If
                If Ok = True Then
                    If Not IsNull(TblConsCepPadrao("Nome")) Then
                        Cpo = TblConsCepPadrao("Nome"): Cpo = Replace(Cpo, "'", "´")
                        SQL = SQL + "Nome = " + AspTip + Cpo + AspTip
                    Else
                        SQL = SQL + "Nome = Null "
                    End If
                End If
                '****************************************************************************************************************
                Ok = False
                If Brancos = False Then Ok = True
                If Brancos = True And IsNull(TblCons("Endereco")) Then Ok = True
                If Not IsNull(TblCons("Endereco")) Then
                    If Trim(TblCons("Endereco")) = "" Then Ok = True
                End If
                If Ok = True Then
                    If Len(SQL) > 17 Then SQL = SQL + " , "
                    If Not IsNull(TblConsCepPadrao("Endereco")) Then
                        Cpo = TblConsCepPadrao("Endereco"): Cpo = Replace(Cpo, "'", "´")
                        SQL = SQL + "Endereco = " + AspTip + Cpo + AspTip
                    Else
                        SQL = SQL + "Endereco = Null "
                    End If
                End If
                '****************************************************************************************************************
                Ok = False
                If Brancos = False Then Ok = True
                If Brancos = True And IsNull(TblCons("Bairro")) Then Ok = True
                If Not IsNull(TblCons("Bairro")) Then
                    If Trim(TblCons("Bairro")) = "" Then Ok = True
                End If
                If Ok = True Then
                    If Len(SQL) > 17 Then SQL = SQL + " , "
                    If Not IsNull(TblConsCepPadrao("Bairro")) Then
                        SQL = SQL + "Bairro = "
                        Cpo = TblConsCepPadrao("Bairro"): Cpo = Replace(Cpo, "'", "´")
                        SQL = SQL + AspTip + Trim(Cpo)
                        If Not IsNull(TblConsCepPadrao("BairroFin")) Then
                            Cpo = TblConsCepPadrao("BairroFin"): Cpo = Replace(Cpo, "'", "´")
                            SQL = SQL + "/" + Trim(Cpo)
                        End If
                        SQL = SQL + AspTip
                    Else
                        SQL = SQL + "Bairro = Null "
                    End If
                End If
                '****************************************************************************************************************
                Ok = False
                If Brancos = False Then Ok = True
                If Brancos = True And IsNull(TblCons("Uf")) Then Ok = True
                If Not IsNull(TblCons("Uf")) Then
                    If Trim(TblCons("Uf")) = "" Then Ok = True
                End If
                If Ok = True Then
                    If Len(SQL) > 17 Then SQL = SQL + " , "
                    If Not IsNull(TblConsCepPadrao("Uf")) Then
                        Cpo = TblConsCepPadrao("Uf"): Cpo = Replace(Cpo, "'", "´")
                        SQL = SQL + "Uf = " + AspTip + Cpo + AspTip
                    Else
                        SQL = SQL + "Uf = Null"
                    End If
                End If
                '****************************************************************************************************************
                If Len(SQL) > 17 Then
                    SQL = SQL + " WHERE Codigo = " + AspTip + CepPadrao + AspTip
                    SQL = Replace(SQL, "À", "A")
                    SQL = Replace(SQL, "Á", "A")
                    SQL = Replace(SQL, "À", "A")
                    SQL = Replace(SQL, "À", "A")
                    SQL = Replace(SQL, "Â", "A")
                    SQL = Replace(SQL, "Ã", "A")
                    SQL = Replace(SQL, "Ä", "A")
                    SQL = Replace(SQL, "Ç", "C")
                    SQL = Replace(SQL, "È", "E")
                    SQL = Replace(SQL, "É", "E")
                    SQL = Replace(SQL, "Ê", "E")
                    SQL = Replace(SQL, "Ë", "E")
                    SQL = Replace(SQL, "Ì", "I")
                    SQL = Replace(SQL, "Í", "I")
                    SQL = Replace(SQL, "Î", "I")
                    SQL = Replace(SQL, "Ï", "I")
                    SQL = Replace(SQL, "Ò", "O")
                    SQL = Replace(SQL, "Ó", "O")
                    SQL = Replace(SQL, "Ô", "O")
                    SQL = Replace(SQL, "Õ", "O")
                    SQL = Replace(SQL, "Ö", "O")
                    SQL = Replace(SQL, "Ù", "U")
                    SQL = Replace(SQL, "Ú", "U")
                    SQL = Replace(SQL, "Û", "U")
                    SQL = Replace(SQL, "Ü", "U")
                    AbreTabela.SqlSELECT (SQL)
                End If
                FrmCepPadrao.Caption = Titulo + "      CEP:" + CepPadrao
            End If
            Set TblConsCepPadrao = Nothing
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        FrmCepPadrao.Caption = Titulo
        Screen.MousePointer = 0
    End If
End Sub
Private Sub AjustarAcento()
    Msg = MsgBox(UCase("Deseja ajustar acentos e cedilhas da Tabela de Cep Padrão ???" + Chr(13) + Chr(13) + "Levará um tempo consideravel"), vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        Msg = MsgBox(UCase("REALMENTE FARÁ" + Chr(13) + Chr(13) + "ajuste dos acentos e cedilhas da Tabela de Cep Padrão ???" + Chr(13) + Chr(13) + "Levará um tempo consideravel"), vbCritical + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            Titulo = FrmCepPadrao.Caption
            SQL = " SELECT * FROM CepPadrao Order By Codigo"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = "UPDATE CepPadrao SET "
                If Not IsNull(TblCons("Nome")) Then
                    Cpo = TblCons("Nome"): Cpo = Replace(Cpo, "'", "´")
                    SQL = SQL + "Nome = " + AspTip + Cpo + AspTip + ", "
                Else
                    SQL = SQL + "Nome = Null"
                End If
                If Not IsNull(TblCons("Endereco")) Then
                    Cpo = TblCons("Endereco"): Cpo = Replace(Cpo, "'", "´")
                    SQL = SQL + "Endereco = " + AspTip + Cpo + AspTip + ", "
                Else
                    SQL = SQL + "Endereco = Null , "
                End If
                If Not IsNull(TblCons("Bairro")) Then
                    Cpo = TblCons("Bairro"): Cpo = Replace(Cpo, "'", "´")
                    SQL = SQL + "Bairro = " + AspTip + Trim(Cpo) + AspTip + ", "
                Else
                    SQL = SQL + "Bairro = Null , "
                End If
                If Not IsNull(TblCons("BairroFin")) Then
                    Cpo = TblCons("BairroFin"): Cpo = Replace(Cpo, "'", "´")
                    SQL = SQL + "BairroFin = " + AspTip + Trim(Cpo) + AspTip + ", "
                Else
                    SQL = SQL + "BairroFin = Null , "
                End If
                If Not IsNull(TblCons("Uf")) Then
                    Cpo = TblCons("Uf"): Cpo = Replace(Cpo, "'", "´")
                    SQL = SQL + "Uf = " + AspTip + Cpo + AspTip
                Else
                    SQL = SQL + "Uf = Null"
                End If
                SQL = SQL + " WHERE Codigo = " + AspTip + TblCons("Codigo") + AspTip
                SqlAntes = SQL
                SQL = Replace(SQL, "À", "A")
                SQL = Replace(SQL, "Á", "A")
                SQL = Replace(SQL, "À", "A")
                SQL = Replace(SQL, "À", "A")
                SQL = Replace(SQL, "Â", "A")
                SQL = Replace(SQL, "Ã", "A")
                SQL = Replace(SQL, "Ä", "A")
                SQL = Replace(SQL, "Ç", "C")
                SQL = Replace(SQL, "È", "E")
                SQL = Replace(SQL, "É", "E")
                SQL = Replace(SQL, "Ê", "E")
                SQL = Replace(SQL, "Ë", "E")
                SQL = Replace(SQL, "Ì", "I")
                SQL = Replace(SQL, "Í", "I")
                SQL = Replace(SQL, "Î", "I")
                SQL = Replace(SQL, "Ï", "I")
                SQL = Replace(SQL, "Ò", "O")
                SQL = Replace(SQL, "Ó", "O")
                SQL = Replace(SQL, "Ô", "O")
                SQL = Replace(SQL, "Õ", "O")
                SQL = Replace(SQL, "Ö", "O")
                SQL = Replace(SQL, "Ù", "U")
                SQL = Replace(SQL, "Ú", "U")
                SQL = Replace(SQL, "Û", "U")
                SQL = Replace(SQL, "Ü", "U")
                If SqlAntes <> SQL Then
                    AbreTabela.SqlSELECT (SQL)
                    FrmCepPadrao.Caption = Titulo + "      CEP:" + TblCons("Codigo")
                End If
                TblCons.MoveNext
            Wend
            Set TblCons = Nothing
            FrmCepPadrao.Caption = Titulo
            Screen.MousePointer = 0
        End If
    End If
End Sub
