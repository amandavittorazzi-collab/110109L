VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivCFOP 
   Caption         =   "Cadastro de CFOP-Codigos Fiscais de Operações"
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
   Icon            =   "FrmLivCFOP.frx":0000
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
      Top             =   390
      Width           =   11355
      Begin VB.TextBox TxtContaDescricao 
         Height          =   315
         Left            =   3765
         MaxLength       =   50
         TabIndex        =   16
         Tag             =   "2"
         Top             =   3030
         Width           =   7335
      End
      Begin VB.TextBox TxtConta 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   20
         TabIndex        =   15
         Tag             =   "2"
         Top             =   3030
         Width           =   2280
      End
      Begin VB.TextBox TxtCiap 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   9330
         MaxLength       =   1
         TabIndex        =   6
         Top             =   1980
         Width           =   270
      End
      Begin VB.TextBox TxtContaContabil 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   19
         TabIndex        =   12
         Tag             =   "2"
         Top             =   2700
         Width           =   2280
      End
      Begin VB.TextBox TxtCodBaseCred 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3300
         MaxLength       =   2
         TabIndex        =   18
         Tag             =   "0"
         Top             =   3360
         Width           =   420
      End
      Begin VB.TextBox TxtServico 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10800
         MaxLength       =   1
         TabIndex        =   8
         Top             =   2000
         Width           =   270
      End
      Begin VB.TextBox TxtCfopST 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4440
         MaxLength       =   4
         TabIndex        =   4
         Top             =   2000
         Width           =   600
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   4
         TabIndex        =   2
         Top             =   2000
         Width           =   600
      End
      Begin VB.TextBox TxtNome 
         Height          =   315
         Left            =   1450
         MaxLength       =   150
         TabIndex        =   10
         Top             =   2350
         Width           =   9660
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   20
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
         TabIndex        =   21
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCFOP.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   22
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCFOP.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   23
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
         TabIndex        =   24
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCFOP.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   25
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCFOP.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   26
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivCFOP.frx":2612
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   27
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   28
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
         WindowShowGroupTree=   -1  'True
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
            NumListImages   =   8
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCFOP.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCFOP.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCFOP.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCFOP.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCFOP.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCFOP.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCFOP.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCFOP.frx":49A0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Index           =   5
         Left            =   10650
         TabIndex        =   30
         ToolTipText     =   "EFETIVAR"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivCFOP.frx":4CBC
      End
      Begin VB.Label LblConta 
         AutoSize        =   -1  'True
         Caption         =   "&Conta Contábil :"
         Height          =   210
         Left            =   150
         TabIndex        =   14
         Top             =   3030
         Width           =   1125
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Ciap :"
         Height          =   210
         Left            =   8800
         TabIndex        =   5
         Top             =   1980
         Width           =   405
      End
      Begin VB.Label LblContaContabil 
         AutoSize        =   -1  'True
         Caption         =   "&Cta.Referêncial :"
         Height          =   210
         Left            =   150
         TabIndex        =   11
         Top             =   2700
         Width           =   1200
      End
      Begin VB.Label LblContaContabilDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   3765
         TabIndex        =   13
         Top             =   2700
         Width           =   7335
      End
      Begin VB.Label LblCodBaseCredDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   3765
         TabIndex        =   19
         Top             =   3360
         Width           =   7335
      End
      Begin VB.Label LblNatBaseCred 
         AutoSize        =   -1  'True
         Caption         =   "&Natureza Base Cred Entradas Pis/Cofins:"
         Height          =   210
         Left            =   150
         TabIndex        =   17
         Top             =   3360
         Width           =   2970
      End
      Begin VB.Label LblServico 
         AutoSize        =   -1  'True
         Caption         =   "Serviço :"
         Height          =   210
         Left            =   10100
         TabIndex        =   7
         Top             =   2000
         Width           =   645
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Cfop ST :"
         Height          =   210
         Left            =   3600
         TabIndex        =   3
         ToolTipText     =   "Cfop Vinculado para Substituição Tributária"
         Top             =   2000
         Width           =   675
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Cfop :"
         Height          =   210
         Left            =   150
         TabIndex        =   1
         Top             =   2000
         Width           =   435
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   150
         TabIndex        =   9
         Top             =   2350
         Width           =   495
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   29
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
Attribute VB_Name = "FrmLivCFOP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblLivCfop As Recordset
Dim TblLivCfopAux As Recordset
Dim Codigo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    Ativa_Botao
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
    CmdOkEfetivar(5).Visible = True
    CmdAtualizar.Visible = False
    CmdOkEfetivar(5).Visible = False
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
    CmdOkEfetivar(5).Visible = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtNome.Enabled = True
    TxtContaContabil.Enabled = True
    TxtConta.Enabled = True
    TxtContaDescricao.Enabled = True
    TxtCfopST.Enabled = True
    TxtCiap.Enabled = True
    TxtServico.Enabled = True
    TxtCodBaseCred.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtContaContabil.Enabled = False
    TxtConta.Enabled = False
    TxtContaDescricao.Enabled = False
    TxtCfopST.Enabled = False
    TxtCiap.Enabled = False
    TxtServico.Enabled = False
    TxtCodBaseCred.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(TblLivCfop("Codigo"))
    Set TblLivCfopAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivCfopAux("Codigo"))) Then TxtCodigo = Trim(TblLivCfopAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblLivCfopAux("Nome"))) Then TxtNome = Trim(TblLivCfopAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblLivCfopAux("ContaContabil"))) Then TxtContaContabil = Trim(TblLivCfopAux("ContaContabil")) Else TxtContaContabil = ""
    If Not (IsNull(TblLivCfopAux("Conta"))) Then TxtConta = Trim(TblLivCfopAux("Conta")) Else TxtConta = ""
    If Not (IsNull(TblLivCfopAux("ContaDescricao"))) Then TxtContaDescricao = Trim(TblLivCfopAux("ContaDescricao")) Else TxtContaDescricao = ""
    If Not (IsNull(TblLivCfopAux("CfopST"))) Then TxtCfopST = Trim(TblLivCfopAux("CfopST")) Else TxtCfopST = ""
    If Not (IsNull(TblLivCfopAux("Ciap"))) Then TxtCiap = Trim(TblLivCfopAux("Ciap")) Else TxtCiap = ""
    If Not (IsNull(TblLivCfopAux("Servico"))) Then TxtServico = Trim(TblLivCfopAux("Servico")) Else TxtServico = ""
    If Not (IsNull(TblLivCfopAux("CodBaseCred"))) Then TxtCodBaseCred = Trim(TblLivCfopAux("CodBaseCred")) Else TxtCodBaseCred = ""
    Codigo = TxtCodigo
    DescricaoContaContabil
    DescricaoCodBaseCred
    Set TblLivCfopAux = Nothing
End Sub
Private Sub Gravar_Tabela()
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A150"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "ContaContabil": CpoTxt(NCpo) = TxtContaContabil: CpoMas(NCpo) = "A19"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Conta": CpoTxt(NCpo) = TxtConta: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "ContaDescricao": CpoTxt(NCpo) = TxtContaDescricao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CfopST": CpoTxt(NCpo) = TxtCfopST: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Ciap": CpoTxt(NCpo) = TxtCiap: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Servico": CpoTxt(NCpo) = TxtServico: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CodBaseCred": CpoTxt(NCpo) = TxtCodBaseCred: CpoMas(NCpo) = "##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE LivCfop WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = " INSERT INTO LivCfop(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + CpoTmp(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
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
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivCfop SET " + Chr(13)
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
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtNome = ""
    TxtContaContabil = ""
    TxtConta = ""
    TxtContaDescricao = ""
    TxtCfopST = ""
    TxtCiap = ""
    TxtServico = ""
    LblContaContabilDescricao.Caption = ""
    TxtCodBaseCred = ""
    LblCodBaseCredDescricao = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
   'If TxtContaContabil = "" Then TxtContaContabil.SetFocus: Exit Sub
   'If TxtConta = "" Then TxtConta.SetFocus: Exit Sub
   'If TxtContaDescricao = "" Then TxtContaDescricao.SetFocus: Exit Sub
    If TxtConta <> "" And TxtContaDescricao = "" Then TxtContaDescricao.SetFocus: Exit Sub
    If TxtContaDescricao <> "" And TxtConta = "" Then TxtConta.SetFocus: Exit Sub
    If TxtCodigo = "0000" Then TxtNome = "NÃO DEFINIDO"
    If TxtCfopST = "" Then TxtCfopST.SetFocus: Exit Sub
   'If TxtCiap = "" Then TxtCiap.SetFocus: Exit Sub
   'If TxtServico = "" Then TxtServico.SetFocus: Exit Sub
   'If TxtCodBaseCred = "" Then TxtCodBaseCred.SetFocus: Exit Sub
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
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivCfop.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivCfop"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivCFOP.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblLivCfop = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivCfop.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção")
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
Private Sub CmdOkEfetivar_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    Botao_Gravar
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
    TblLivCfop.MoveFirst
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
    If TblLivCfop.BOF Then Exit Sub
    TblLivCfop.MovePrevious
    If TblLivCfop.BOF Then Exit Sub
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
    If TblLivCfop.EOF Then Exit Sub
    TblLivCfop.MoveNext
    If TblLivCfop.EOF Then Exit Sub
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
    TblLivCfop.MoveLast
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
    On Error Resume Next
    Navega.SelStart = TblLivCfop.AbsolutePosition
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
    TblLivCfop.MoveFirst
    TblLivCfop.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM LivCfop"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM LivCfop ORDER BY Codigo"
    Set TblLivCfop = AbreTabela.SqlSELECT(SQL)
    TblLivCfop.MoveFirst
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
    On Error Resume Next
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM LivCfop"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM LivCfop ORDER BY Nome"
    Set TblLivCfop = AbreTabela.SqlSELECT(SQL)
    TblLivCfop.MoveFirst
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
        Set Foco = Me.TxtCodigo
        FrmGridLivCFOP.Show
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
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
    MascTip = "####": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If TxtCodigo = "0000" Then TxtNome = "NÃO DEFINIDO": TxtCfopST = "0000"
    SQL = " SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblLivCfop = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivCfop.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção"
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
            MsgBox "Não Cadastrado", vbExclamation, "Atenção"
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
     If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtContaContabil_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaContabil.SelStart = 0
    TxtContaContabil.SelLength = Len(TxtContaContabil)
    TxtContaContabil.BackColor = &H80000016
End Sub
Private Sub TxtContaContabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaContabil = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtContaContabil
        FrmGridContSpedEcfPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaContabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaContabil_LostFocus()
    TxtContaContabil.BackColor = &H80000005
    MensStatusBar ""
    DescricaoContaContabil
End Sub
Private Sub DescricaoContaContabil()
    If TxtContaContabil = "" Then
       LblContaContabilDescricao.Caption = ""
       Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM ContSpedEcfPlano WHERE Classificacao = " + MSqlStr(TxtContaContabil)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaContabilDescricao.Caption = TblCons("Descricao")
    Else
        LblContaContabilDescricao.Caption = ""
        If TxtContaContabil <> "" Then
            MsgBox "ContaContabil Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtContaContabil = ""
            TxtContaContabil.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtConta_GotFocus()
   'MensStatusBar "[F1]-Grid"
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
   'If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
   '    TxtConta = ""
   '    FocoPoint = True
   '    FGrid = True
   '    Set Foco = Me.TxtConta
   '    FrmGridContSpedEcfPlano.Show
   'End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta_LostFocus()
    TxtConta.BackColor = &H80000005
    MensStatusBar ""
    If Trim(TxtConta) = "" Then
       TxtContaDescricao = ""
    End If
End Sub
Private Sub TxtContaDescricao_GotFocus()
    TxtContaDescricao.SelStart = 0
    TxtContaDescricao.SelLength = Len(TxtContaDescricao)
    TxtContaDescricao.BackColor = &H80000016
End Sub
Private Sub TxtContaDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaDescricao_LostFocus()
    TxtContaDescricao.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtCfopSt_GotFocus()
    TxtCfopST.SelStart = 0
    TxtCfopST.SelLength = Len(TxtCfopST)
    TxtCfopST.BackColor = &H80000016
End Sub
Private Sub TxtCodBaseCred_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCodBaseCred.SelStart = 0
    TxtCodBaseCred.SelLength = Len(TxtCodBaseCred)
    TxtCodBaseCred.BackColor = &H80000016
End Sub
Private Sub TxtCodBaseCred_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodBaseCred = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCodBaseCred
        FrmGridLivsPedPisCofinsBaseCalc.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodBaseCred_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodBaseCred_LostFocus()
    TxtCodBaseCred.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCodBaseCred) <> 0 Then
        TxtCodBaseCred = MFormat(TxtCodBaseCred, "##")
        DescricaoCodBaseCred
    End If
End Sub
Private Sub DescricaoCodBaseCred()
    If TxtCodBaseCred = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivsPedPisCofinsBaseCalc WHERE Codigo = " + MSqlStr(TxtCodBaseCred)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCodBaseCredDescricao.Caption = TblCons("Nome")
    Else
        LblCodBaseCredDescricao.Caption = ""
        If TxtCodBaseCred <> "" Then
            MsgBox "CodBaseCred Não Cadastrado", vbExclamation, "Atenção"
            TxtCodBaseCred = ""
            TxtCodBaseCred.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCfopSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCfopSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfopSt_LostFocus()
    TxtCfopST.BackColor = &H80000005
    TxtCfopST = MFormat(TxtCfopST, "####")
End Sub
Private Sub TxtCiap_GotFocus()
    TxtCiap.SelStart = 0
    TxtCiap.SelLength = Len(TxtCiap)
    TxtCiap.BackColor = &H80000016
End Sub
Private Sub TxtCiap_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCiap_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCiap_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCiap_LostFocus()
    TxtCiap.BackColor = &H80000005
End Sub
Private Sub TxtCiap_DblClick()
    If Trim(TxtCiap) = "" Then TxtCiap = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCiap = "X" Then TxtCiap = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtServico_GotFocus()
    TxtServico.SelStart = 0
    TxtServico.SelLength = Len(TxtServico)
    TxtServico.BackColor = &H80000016
End Sub
Private Sub TxtServico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtServico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtServico_DblClick: KeyAscii = 0
End Sub
Private Sub TxtServico_LostFocus()
    TxtServico.BackColor = &H80000005
End Sub
Private Sub TxtServico_DblClick()
    If Trim(TxtServico) = "" Then TxtServico = "X": Sendkeys "{TAB}": Exit Sub
    If TxtServico = "X" Then TxtServico = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
