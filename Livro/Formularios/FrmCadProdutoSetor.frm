VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadProdutoSetor 
   Caption         =   "Cadastro de Setores de Vendas de Produtos"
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
   Icon            =   "FrmCadProdutoSetor.frx":0000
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
      Begin VB.TextBox TxtServico 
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
         Left            =   3000
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   6
         ToolTipText     =   "Quando marcado busca do Similar quando solicitado no cadastro de produtos "
         Top             =   2400
         Width           =   330
      End
      Begin VB.TextBox TxtIvaPvv 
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
         Left            =   3000
         MaxLength       =   30
         TabIndex        =   4
         ToolTipText     =   "Quando marcado busca do Similar quando solicitado no cadastro de produtos "
         Top             =   1900
         Width           =   330
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3000
         MaxLength       =   2
         TabIndex        =   2
         Top             =   1400
         Width           =   420
      End
      Begin VB.TextBox TxtNome 
         Height          =   315
         Left            =   3000
         MaxLength       =   30
         TabIndex        =   8
         Top             =   2900
         Width           =   3600
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   9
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
         TabIndex        =   10
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoSetor.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   11
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoSetor.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   12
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
         TabIndex        =   13
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoSetor.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   14
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoSetor.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   15
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadProdutoSetor.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   16
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Descrição"
         Height          =   195
         Left            =   7360
         TabIndex        =   17
         Top             =   5220
         Width           =   2000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10950
         Top             =   5610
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
         Left            =   1140
         Top             =   5520
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   9
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoSetor.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoSetor.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoSetor.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoSetor.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoSetor.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoSetor.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoSetor.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoSetor.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoSetor.frx":46FC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10500
         TabIndex        =   20
         ToolTipText     =   "EFETIVAR"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCadProdutoSetor.frx":4A16
      End
      Begin VB.Label LblPadrao 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblPadrao"
         Height          =   270
         Left            =   7410
         TabIndex        =   19
         Top             =   1140
         Width           =   780
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Serviço :"
         Height          =   210
         Left            =   1500
         TabIndex        =   5
         Top             =   2400
         Width           =   645
      End
      Begin VB.Label Label1 
         Caption         =   "&IVA / PVV      ou   Pauta Obrigatório :"
         Height          =   480
         Left            =   1530
         TabIndex        =   3
         Top             =   1860
         Width           =   1380
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   1500
         TabIndex        =   1
         Top             =   1400
         Width           =   585
      End
      Begin VB.Label LblDescricao 
         AutoSize        =   -1  'True
         Caption         =   "&Descrição :"
         Height          =   195
         Left            =   1500
         TabIndex        =   7
         Top             =   2900
         Width           =   810
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   18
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
         NumButtons      =   11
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
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCadProdutoSetor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblCadProdutoSetor As Recordset
Dim TblCadProdutoSetorAux As Recordset
Dim Codigo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '********************************************************************************
    If RegistroExiste("CadProdutoSetor", "Codigo", "00") = False Then SQL = " INSERT INTO CadProdutoSetor(Codigo,Nome) VALUES ('00','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadProdutoSetor", "Codigo", "80") = False Then SQL = " INSERT INTO CadProdutoSetor(Codigo,Nome) VALUES ('80','SERVIÇOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadProdutoSetor", "Codigo", "90") = False Then SQL = " INSERT INTO CadProdutoSetor(Codigo,Nome) VALUES ('90','COMBUSTIVEIS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadProdutoSetor", "Codigo", "96") = False Then SQL = " INSERT INTO CadProdutoSetor(Codigo,Nome) VALUES ('96','ALMOXARIFADO-MANUTENÇÃO GERAL')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadProdutoSetor", "Codigo", "97") = False Then SQL = " INSERT INTO CadProdutoSetor(Codigo,Nome) VALUES ('97','ALMOXARIFADO-OBRAS CIVIS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadProdutoSetor", "Codigo", "98") = False Then SQL = " INSERT INTO CadProdutoSetor(Codigo,Nome) VALUES ('98','ALMOXARIFADO-OFICINA DE AUTOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadProdutoSetor", "Codigo", "99") = False Then SQL = " INSERT INTO CadProdutoSetor(Codigo,Nome) VALUES ('99','ALMOXARIFADO-MATERIAL CONSUMO')": AbreTabela.SqlSELECT (SQL)
    '********************************************************************************
    Ativa_Botao
    '********************************************************************************
    LblPadrao = ""
    LblPadrao = LblPadrao + "80...89 SERVIÇOS" + vbCrLf
    LblPadrao = LblPadrao + "90 COMBUSTIVEIS" + vbCrLf
    LblPadrao = LblPadrao + "96 ALMOXARIFADO-MANUTENÇÃO GERAL" + vbCrLf
    LblPadrao = LblPadrao + "97 ALMOXARIFADO-OBRAS CIVIS" + vbCrLf
    LblPadrao = LblPadrao + "98 ALMOXARIFADO-OFICINA DE AUTOS" + vbCrLf
    LblPadrao = LblPadrao + "99 ALMOXARIFADO-MATERIAL CONSUMO"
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
    '********************************************************************************
    '                    HELP
    '********************************************************************************
    Arq = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
    If Not (ArquivExiste(Arq)) Then
        On Error GoTo ExitBoton
        For A = 1 To 30
            Txt = TlbOpcoes.Buttons(A).Caption
        Next A
ExitBoton:
        On Error GoTo 0
        TlbOpcoes.Buttons(A - 2).Visible = False
        TlbOpcoes.Buttons(A - 1).Visible = False
    End If
    '********************************************************************************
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
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtNome.Enabled = True
    TxtIvaPvv.Enabled = True
    TxtServico.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtIvaPvv.Enabled = False
    TxtServico.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadProdutoSetor WHERE Codigo = " + AspTip + TblCadProdutoSetor("Codigo") + AspTip
    Set TblCadProdutoSetorAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadProdutoSetorAux("Codigo"))) Then TxtCodigo = Trim(TblCadProdutoSetorAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCadProdutoSetorAux("Nome"))) Then TxtNome = Trim(TblCadProdutoSetorAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblCadProdutoSetorAux("IvaPvv"))) Then TxtIvaPvv = Trim(TblCadProdutoSetorAux("IvaPvv")) Else TxtIvaPvv = ""
    If Not (IsNull(TblCadProdutoSetorAux("Servico"))) Then TxtServico = Trim(TblCadProdutoSetorAux("Servico")) Else TxtServico = ""
    Codigo = TxtCodigo
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "IvaPvv": CpoTxt(NCpo) = TxtIvaPvv: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Servico": CpoTxt(NCpo) = TxtServico: CpoMas(NCpo) = "A1"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE FROM CadProdutoSetor WHERE Codigo = " + MSqlStr(TxtCodigo)
        On Error GoTo Integridade
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '*********************** MULTIUSUARIO ***************************
        SQL = " SELECT Max(Codigo) FROM CadProdutoSetor"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxCodigo = 0
        If Not (TblCons.EOF) Then MaxCodigo = TblCons(0)
        Set TblCons = Nothing
        '****************************************************************
        Mult = False
10             SQL = " SELECT * FROM CadProdutoSetor WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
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
        SQL = " INSERT INTO CadProdutoSetor(" + Chr(13)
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
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadProdutoSetor SET " + Chr(13)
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
                    SQL = SQL + Cpo(A) + " = " + CpoDad + " ," + Chr(13)
                Else
                    SQL = SQL + Cpo(A) + " = " + CpoDad
                End If
            Else
                If A <> NCpo Then
                    SQL = SQL + Cpo(A) + " = NULL , " + Chr(13)
                Else
                    SQL = SQL + Cpo(A) + " = NULL"
                End If
            End If
        Next A
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção !!!"
        Screen.MousePointer = 0
        Exit Sub
    End If
    On Error GoTo 0
ExitSub:
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtNome = ""
    TxtIvaPvv = ""
    TxtServico = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    Dim Controle As Control
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ALL_TAB_COLUMNS " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "  TABLE_NAME = " + AspTip + UCase("CadProdutoSetor") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER =" + MSqlStr(UCase(CaminhoOracle))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " NULLABLE = " + MSqlStr("N") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            For Each Controle In Me
                If TypeOf Controle Is TextBox Then
                    If UCase(Controle.Name) = UCase("Txt" + TblCons("Coluna")) Then
                        If Controle = "" Then Controle.SetFocus: Set TblCons = Nothing: Exit Sub
                    End If
                End If
            Next
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    'If TxtCodigo = "" Then TxtCodigo.SetFocus : Exit Sub
    'If TxtNome  = "" Then TxtNome.SetFocus : Exit Sub
    '-----------------------------------------------------------------------------------------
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
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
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
        DoEvents
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadProdutoSetor.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CadProdutoSetor"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadProdutoSetor.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    If Button.Key = "CmdSobre" Then
        HelpHtm = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
        FrmHelpHtm.Show
        Exit Sub
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CadProdutoSetor WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadProdutoSetor = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadProdutoSetor.EOF) Then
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
    'OptCodigo_Click
    'Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    Botao_Gravar
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    '--------------------------------------------------------------
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
    Limpa_Campos
    'End If
    '--------------------------------------------------------------
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
    If Opcao <> "I" Then
        Limpa_Campos
    End If
    Ativa_Botao
    Exit Sub
End If
End Sub
Private Sub Primeiro_Click()
    TblCadProdutoSetor.MoveFirst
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
    On Error Resume Next
    If TblCadProdutoSetor.BOF Then Exit Sub
    TblCadProdutoSetor.MovePrevious
    If TblCadProdutoSetor.BOF Then Exit Sub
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
    On Error Resume Next
    If TblCadProdutoSetor.EOF Then Exit Sub
    TblCadProdutoSetor.MoveNext
    If TblCadProdutoSetor.EOF Then Exit Sub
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
    On Error Resume Next
    TblCadProdutoSetor.MoveLast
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
    On Error Resume Next
    If Navega.Value + Valor >= 0 Or Navega.Value + Valor <= Navega.Max Then
        Navega.SelStart = Navega.Value + Valor
    End If
    Navega.SelStart = TblCadProdutoSetor.AbsolutePosition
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
    TblCadProdutoSetor.MoveFirst
    TblCadProdutoSetor.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM CadProdutoSetor"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = " SELECT Codigo FROM CadProdutoSetor ORDER BY Codigo"
    Set TblCadProdutoSetor = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoSetor.MoveFirst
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
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM CadProdutoSetor"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = " SELECT Codigo FROM CadProdutoSetor ORDER BY Nome"
    Set TblCadProdutoSetor = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoSetor.MoveFirst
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
    If Opcao = "I" Then
        SQL = " SELECT Max(CadProdutoSetor.Codigo) AS Codigo FROM CadProdutoSetor"
        Set TblCadProdutoSetor = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblCadProdutoSetor("Codigo")) Then
            TxtCodigo = "1"
        Else
            TxtCodigo = CStr(Val(TblCadProdutoSetor("Codigo")) + 1)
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
        FrmGridCadProdutoSetor.Show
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
    If TxtCodigo >= "80" And TxtCodigo <= "89" Then
       TxtServico = "X"
    Else
       TxtServico = ""
    End If
    SQL = " SELECT Codigo FROM CadProdutoSetor WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadProdutoSetor = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadProdutoSetor.EOF) Then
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
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtIvaPvv_DblClick()
    If Trim(TxtIvaPvv) = "" Then TxtIvaPvv = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtIvaPvv) = "X" Then TxtIvaPvv = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtIvaPvv_GotFocus()
    TxtIvaPvv.SelStart = 0
    TxtIvaPvv.SelLength = Len(TxtIvaPvv)
    TxtIvaPvv.BackColor = &H80000016
End Sub
Private Sub TxtIvaPvv_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIvaPvv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtIvaPvv_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIvaPvv_LostFocus()
    TxtIvaPvv.BackColor = &H80000005
End Sub
Private Sub TxtServico_DblClick()
    If Trim(TxtServico) = "" Then TxtServico = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtServico) = "X" Then TxtServico = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtServico_GotFocus()
    TxtServico.SelStart = 0
    TxtServico.SelLength = Len(TxtServico)
    TxtServico.BackColor = &H80000016
End Sub
Private Sub TxtServico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtServico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtServico_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtServico_LostFocus()
    TxtServico.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
