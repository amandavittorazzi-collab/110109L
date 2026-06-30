VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmMnuUsuario 
   Caption         =   "Cadastro de Usuários"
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
   Icon            =   "FrmMnuUsuario.frx":0000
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
      Begin VB.CheckBox ChkPri 
         Caption         =   "(VEN)   LIBERADO PARA PREÇO LIVRE DE VENDA"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   7
         Left            =   5500
         TabIndex        =   34
         Top             =   3900
         Width           =   5500
      End
      Begin VB.CheckBox ChkPri 
         Caption         =   "(CX)    LIBERADO PARA FECHAMENTO DE CAIXA"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   6
         Left            =   5500
         TabIndex        =   33
         Top             =   3700
         Width           =   5500
      End
      Begin VB.CheckBox ChkPri 
         Caption         =   "(COM)   LIBERADO PARA PEDIDO EM QUALQUER EMPRESA"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   5
         Left            =   5500
         TabIndex        =   32
         Top             =   3500
         Width           =   5500
      End
      Begin VB.CheckBox ChkPri 
         Caption         =   "(ALM)   LIBERADO GERAL PARA ALMOXARIFADO"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   4
         Left            =   5500
         TabIndex        =   31
         Top             =   3300
         Width           =   5500
      End
      Begin VB.CheckBox ChkPri 
         Caption         =   "(FISCO) LIBERADO LIVROS/GEMS/PEDIDOS"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   3
         Left            =   5500
         TabIndex        =   30
         Top             =   3100
         Width           =   5500
      End
      Begin VB.CheckBox ChkPri 
         Caption         =   "(ADM)   LIBERADO GEMS/ETC"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   2
         Left            =   5500
         TabIndex        =   29
         Top             =   2900
         Width           =   5500
      End
      Begin VB.CheckBox ChkPri 
         Caption         =   "(DBA)   LIBERADO TUDO "
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   1
         Left            =   5500
         TabIndex        =   28
         Top             =   2700
         Width           =   5500
      End
      Begin VB.TextBox TxtSuplente 
         Height          =   315
         Left            =   1380
         MaxLength       =   30
         TabIndex        =   10
         Top             =   2500
         Width           =   3500
      End
      Begin VB.TextBox TxtSubstituto 
         Height          =   315
         Left            =   1380
         MaxLength       =   30
         TabIndex        =   8
         Top             =   2150
         Width           =   3500
      End
      Begin VB.TextBox TxtLider 
         Height          =   315
         Left            =   1380
         MaxLength       =   30
         TabIndex        =   6
         Top             =   1800
         Width           =   3500
      End
      Begin VB.TextBox TxtCodigo 
         Height          =   315
         Left            =   1380
         MaxLength       =   30
         TabIndex        =   2
         Top             =   1100
         Width           =   3500
      End
      Begin VB.TextBox TxtNome 
         Height          =   315
         Left            =   1380
         MaxLength       =   30
         TabIndex        =   4
         Top             =   1450
         Width           =   3500
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   11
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
         TabIndex        =   12
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmMnuUsuario.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   13
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmMnuUsuario.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   14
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
         TabIndex        =   15
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmMnuUsuario.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   16
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmMnuUsuario.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   17
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmMnuUsuario.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Apelido"
         Height          =   195
         Left            =   5535
         TabIndex        =   18
         Top             =   5220
         Value           =   -1  'True
         Width           =   1395
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7050
         TabIndex        =   19
         Top             =   5220
         Width           =   735
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10830
         Top             =   5370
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
               Picture         =   "FrmMnuUsuario.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmMnuUsuario.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmMnuUsuario.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmMnuUsuario.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmMnuUsuario.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmMnuUsuario.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmMnuUsuario.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmMnuUsuario.frx":43E0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblExclusao 
         Alignment       =   2  'Center
         Caption         =   "EXCLUINDO DA TABELA MNUUSUARIO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   975
         Left            =   60
         TabIndex        =   37
         Top             =   3450
         Visible         =   0   'False
         Width           =   5385
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "(VEN)   LIBERADO PARA PREÇO LIVRE DE VENDA"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   165
         Left            =   5505
         TabIndex        =   36
         Top             =   2100
         Width           =   4410
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "(CX)    LIBERADO PARA FECHAMENTO DE CAIXA"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   165
         Left            =   5505
         TabIndex        =   35
         Top             =   1950
         Width           =   4305
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H00FF0000&
         Caption         =   "PRIVILÉGIOS-COLOQUE NO NOME"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   5500
         TabIndex        =   27
         Top             =   780
         Width           =   5500
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "(COM)   LIBERADO PARA PEDIDO EM QUALQUER EMPRESA"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   165
         Left            =   5505
         TabIndex        =   26
         Top             =   1800
         Width           =   5040
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "(ALM)   LIBERADO GERAL PARA ALMOXARIFADO"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   165
         Left            =   5505
         TabIndex        =   25
         Top             =   1650
         Width           =   4200
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "(FISCO) LIBERADO LIVROS/GEMS/PEDIDOS"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   165
         Left            =   5500
         TabIndex        =   24
         Top             =   1500
         Width           =   5500
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "(ADM)   LIBERADO GEMS/ETC"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   165
         Left            =   5500
         TabIndex        =   23
         Top             =   1350
         Width           =   5500
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "(DBA)   LIBERADO TUDO "
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   165
         Left            =   5500
         TabIndex        =   22
         Top             =   1200
         Width           =   5500
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "&Suplente :"
         Height          =   210
         Left            =   210
         TabIndex        =   9
         Top             =   2500
         Width           =   720
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Substituto :"
         Height          =   210
         Left            =   210
         TabIndex        =   7
         Top             =   2150
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Lider :"
         Height          =   210
         Left            =   210
         TabIndex        =   5
         Top             =   1800
         Width           =   450
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Apelido :"
         Height          =   210
         Left            =   210
         TabIndex        =   1
         Top             =   1100
         Width           =   630
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   210
         TabIndex        =   3
         Top             =   1450
         Width           =   495
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   20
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
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "&Nome :"
      Height          =   195
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   510
   End
End
Attribute VB_Name = "FrmMnuUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblUsuario As Recordset
Dim Codigo As String
Dim SQLUsuario As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    SQL = "SELECT * FROM MnuUsuario ORDER BY Usuario"
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    Ativa_Botao
    TestaUsuario
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Usuarios"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Usuarios"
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
    Limpa_Campos
    Desativa_Campos
    If Opcao = "C" Then
        Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    End If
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
    TxtNome.Enabled = True
    TxtLider.Enabled = True
    TxtSubstituto.Enabled = True
    TxtSuplente.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtLider.Enabled = False
    TxtSubstituto.Enabled = False
    TxtSuplente.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    If Not (IsNull(TblUsuario("Usuario"))) Then TxtCodigo = TblUsuario("Usuario") Else TxtCodigo = ""
    If Not (IsNull(TblUsuario("Nome"))) Then TxtNome = TblUsuario("Nome") Else TxtNome = ""
    If Not (IsNull(TblUsuario("Lider"))) Then TxtLider = TblUsuario("Lider") Else TxtLider = ""
    If Not (IsNull(TblUsuario("Substituto"))) Then TxtSubstituto = TblUsuario("Substituto") Else TxtSubstituto = ""
    If Not (IsNull(TblUsuario("Suplente"))) Then TxtSuplente = TblUsuario("Suplente") Else TxtSuplente = ""
    Codigo = TxtCodigo
    TxtNome.Enabled = True
    If InStr(TblUsuario("Nome"), "(") <> 0 Then
        TxtNome.Enabled = False
    End If
    Privilegio
End Sub
Private Sub Privilegio()
    For AA = 1 To 7
        ChkPri(AA).Value = 0
    Next AA
    Cmp = ""
    Nome = TxtCodigo
    For A = 1 To Len(TblUsuario("Nome"))
        If Mid(TxtNome, A, 1) = ")" Then
            Cmp = Cmp + Mid(TblUsuario("Nome"), A, 1)
            Nome = Nome + Cmp
            For AA = 1 To 7
                If InStr(ChkPri(AA).Caption, Cmp) <> 0 Then
                    ChkPri(AA).Value = 1
                End If
            Next AA
            Cmp = ""
        End If
        If Len(Cmp) <> 0 Then Cmp = Cmp + Mid(TblUsuario("Nome"), A, 1)
        If Mid(TblUsuario("Nome"), A, 1) = "(" Then
            Cmp = Cmp + Mid(TblUsuario("Nome"), A, 1)
        End If
    Next A
    If Len(Cmp) <> 0 Then
        For AA = 1 To 7
            If InStr(ChkPri(AA).Caption, Cmp) <> 0 Then
                ChkPri(AA).Value = 1
            End If
        Next AA
        TxtNome = Nome + Cmp
    Else
        TxtNome = Nome
    End If
End Sub
Private Sub ChkPri_Click(Index As Integer)
    Nome = TxtCodigo
    For A = 1 To 7
        If ChkPri(A).Value = 1 Then
            Nome = Nome + Left(ChkPri(A).Caption, InStr(ChkPri(A).Caption, ")"))
        End If
    Next A
    TxtNome = Nome
    Botao_Gravar
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    If Opcao = "I" Then
        '***************************************** MULTIUSUARIO *****************************************************************
        On Error GoTo 10
        IncOk = 0
10
        SQL = "SELECT * FROM MnuUsuario WHERE Usuario = " + AspTip + Trim(UCase(TxtCodigo)) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Trim(UCase(TxtCodigo)) = CStr(Val(Trim(UCase(TxtCodigo))) + 1)
            MascTip$ = "######": MascCpo = Trim(UCase(TxtCodigo)): Mascara: Trim(UCase(TxtCodigo)) = MascRet$
            IncOk = 1
            GoTo 10
        End If
        Set TblCons = Nothing
        ItemOk = 0
        SQL = "INSERT INTO MnuUsuario("
        If Trim(UCase(TxtCodigo)) <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Usuario": ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Nome": ItemOk = 1
        End If
        If Trim(UCase(TxtLider)) <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Lider": ItemOk = 1
        End If
        If TxtSubstituto <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Substituto": ItemOk = 1
        End If
        If TxtSuplente <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Suplente": ItemOk = 1
        End If
        SQL = SQL + ") "
        SQL = SQL + " VALUES( "
        ItemOk = 0
        If Trim(UCase(TxtCodigo)) <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + Trim(UCase(TxtCodigo)) + AspTip: ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtNome + AspTip: ItemOk = 1
        End If
        If Trim(UCase(TxtLider)) <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + Trim(UCase(TxtLider)) + AspTip: ItemOk = 1
        End If
        If TxtSubstituto <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtSubstituto + AspTip: ItemOk = 1
        End If
        If TxtSuplente <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtSuplente + AspTip: ItemOk = 1
        End If
        SQL = SQL + ") "
        AbreTabela.SqlSELECT (SQL)
        '***************************************** MULTIUSUARIO *****************************************************************
        If IncOk = 1 Then
            MsgBox "Código Mudado ...", vbInformation, "Atenção ! ! !"
        End If
        On Error GoTo 0
        Me.Hide
        Msg = MsgBox("Deseja duplicar os vínculos do " + Trim(UCase(TxtLider)) + " para este usuário ???", vbQuestion + vbYesNo, "Atenção!")
        Me.Show: DoEvents
        If Msg = vbYes Then
            SQL = "INSERT INTO MnuVinculo "
            SQL = SQL + " SELECT "
            SQL = SQL + " Programa,"
            SQL = SQL + " Botao,"
            SQL = SQL + MSqlStr(TxtCodigo) + ","
            SQL = SQL + " BotaoAcesso,"
            SQL = SQL + " PastaAcesso"
            SQL = SQL + " FROM "
            SQL = SQL + " MnuVinculo "
            SQL = SQL + " WHERE "
            SQL = SQL + " Usuario = " + AspTip + Trim(UCase(Trim(UCase(TxtLider)))) + AspTip
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    If Opcao = "E" Then
           Screen.MousePointer = vbHourglass
           LblExclusao.Visible = True
            SQL = " SELECT A.TABLE_NAME AS Tabela ,B.Column_Name AS Coluna " + Chr(13)
            SQL = SQL + " FROM Dba_Constraints  A, Dba_Cons_Columns B" + Chr(13)
            SQL = SQL + " WHERE A.CONSTRAINT_NAME = B.Constraint_Name" + Chr(13)
            SQL = SQL + " AND   A.OWNER = " + MSqlStr(UsuarioOracle) + Chr(13)
            SQL = SQL + " AND   A.R_Constraint_Name  IN (" + Chr(13)
            SQL = SQL + "                                SELECT CONSTRAINT_NAME FROM ALL_CONSTRAINTS WHERE TABLE_NAME = " + UCase(MSqlStr("MnuUsuario")) + Chr(13)
            SQL = SQL + "                                AND CONSTRAINT_TYPE IN ('P')" + Chr(13)
            SQL = SQL + "                                )" + Chr(13)
            SQL = SQL + " GROUP BY A.TABLE_NAME,B.Column_Name"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    LblExclusao.Caption = "EXCLUINDO DA TABELA " + TblCons("Tabela"): DoEvents
                    If UCase(TblCons("Tabela")) <> UCase("MnuVinculo") And UCase(TblCons("Tabela")) <> UCase("MnuUsuario") Then
                        SQL = " UPDATE " + TblCons("Tabela") + " SET " + TblCons("Coluna") + " = " + MSqlStr(CaminhoOracle)
                        SQL = SQL + " WHERE " + TblCons("Coluna") + " = " + MSqlStr(TxtCodigo)
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            LblExclusao.Caption = ""
            SQL = "DELETE FROM MnuVinculo WHERE Usuario =" + AspTip + Trim(UCase(TxtCodigo)) + AspTip
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE FROM MnuUsuario WHERE Usuario=" + AspTip + Trim(UCase(TxtCodigo)) + AspTip
            AbreTabela.SqlSELECT (SQL)
            LblExclusao.Visible = False
    End If
    If Opcao = "A" Or Opcao = "C" Then
        SQL = "UPDATE MnuUsuario SET "
        If Trim(UCase(TxtCodigo)) <> "" Then
            SQL = SQL + "Usuario = " + AspTip + Trim(UCase(Trim(UCase(TxtCodigo)))) + AspTip + ", "
        Else
            SQL = SQL + "Usuario = NULL " + ", "
        End If
        If TxtNome <> "" Then
            SQL = SQL + "Nome = " + AspTip + TxtNome + AspTip + ", "
        Else
            SQL = SQL + "Nome = NULL " + ", "
        End If
        If Trim(UCase(TxtLider)) <> "" Then
            SQL = SQL + "Lider = " + AspTip + Trim(UCase(TxtLider)) + AspTip + ", "
        Else
            SQL = SQL + "Lider = NULL " + ", "
        End If
        If TxtSubstituto <> "" Then
            SQL = SQL + "Substituto = " + AspTip + TxtSubstituto + AspTip + ", "
        Else
            SQL = SQL + "Substituto = NULL " + ", "
        End If
        If TxtSuplente <> "" Then
            SQL = SQL + "Suplente = " + AspTip + TxtSuplente + AspTip
        Else
            SQL = SQL + "Suplente = NULL "
        End If
        SQL = SQL + " WHERE Usuario=" + AspTip + Codigo + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Screen.MousePointer = 0
    Exit Sub
1000
    Screen.MousePointer = 0
    Erro = Err.Description
    If Err.Number = -2147467259 Then
        Cpo1 = InStr(Erro, ".") + 1
        Cpot = InStr(Cpo1, Erro, "'") - Cpo1
        MsgBox "Campo " + Mid(Erro, Cpo1, Cpot) + " deve conter dados." + Chr(13) + Chr(13) + "Não Gravado  !!!", vbExclamation, "Atenção!"
    Else
        MsgBox "Erro: " + CStr(Err.Number) + Chr(13) + "Descrição: " + CStr(Erro), vbExclamation
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtNome = ""
    TxtLider = ""
    TxtSubstituto = ""
    TxtSuplente = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    For AA = 1 To 7
        ChkPri(AA).Value = 0
    Next AA
End Sub
Private Sub Botao_Gravar()
    If Trim(TxtCodigo) = "" Then TxtCodigo.SetFocus: Exit Sub
    If Trim(TxtNome) = "" Then TxtNome.SetFocus: Exit Sub
    If Trim(TxtLider) = "" Then TxtLider.SetFocus: Exit Sub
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
        Navega.Max = PSqlCount("SELECT * FROM  MnuUsuario")
        Navega.SelStart = 1
        TblUsuario.MoveFirst
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "MnuUsuario.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de Usuario"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridMnuUsuario.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            TblUsuario.MoveFirst
            TblUsuario.Find "Usuario = " + MSqlStr(TxtCodigo)
            If Not (TblUsuario.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção ! ! !"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr$(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr$(13) + Chr$(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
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
    TblUsuario.MoveFirst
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
    If TblUsuario.BOF Then Exit Sub
    TblUsuario.MovePrevious
    If TblUsuario.BOF Then Exit Sub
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
    If TblUsuario.EOF Then Exit Sub
    TblUsuario.MoveNext
    If TblUsuario.EOF Then Exit Sub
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
    TblUsuario.MoveLast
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
    Navega.SelStart = TblUsuario.AbsolutePosition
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
    TblUsuario.MoveFirst
    TblUsuario.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    On Error GoTo 1000
    SQL = "SELECT * FROM MnuUsuario ORDER BY Codigo"
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    TblUsuario.MoveFirst
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
1000
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNome_Click()
    On Error GoTo 1000
    SQL = "SELECT * FROM MnuUsuario ORDER BY Nome"
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    TblUsuario.MoveFirst
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
1000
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
        FrmGridMnuUsuario.Show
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
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    TxtCodigo = Trim(TxtCodigo)
    MensStatusBar ""
    If TxtCodigo = "" Then Exit Sub
    TxtCodigo = Replace(TxtCodigo, " ", "")
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtCodigo = "ARQUIVO" Or TxtCodigo = "PADRAO" Then
        MsgBox "Usuario Reservado - Não poderá ser Cadastrado", vbExclamation, "Atenção ! ! !"
        TxtCodigo.SetFocus
        Exit Sub
    End If
    SQL = "SELECT * FROM MnuUsuario WHERE Usuario = " + MSqlStr(TxtCodigo)
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    If Not (TblUsuario.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção ! ! !"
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção ! ! !"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
1000
End Sub
Private Sub TxtNome_GotFocus()
    MensStatusBar "[F1]-Grid"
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
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNome_LostFocus()
    MensStatusBar ""
    TxtNome.BackColor = &H80000005
    TxtNome = Trim(TxtNome)
End Sub
Private Sub TxtLider_GotFocus()
    TxtLider.SelStart = 0
    TxtLider.SelLength = Len(TxtLider)
    TxtLider.BackColor = &H80000016
End Sub
Private Sub TxtLider_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtLider = ""
        FocoPoint = True
        Set Foco = Me.TxtLider
        FrmGridMnuUsuario.Show
    End If
End Sub
Private Sub TxtLider_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtLider_LostFocus()
    TxtLider.BackColor = &H80000005
    If TxtLider = TxtCodigo Then Exit Sub
    TxtLider = Trim(TxtLider)
    If TxtLider <> "" Then
        SQL = "SELECT * FROM MnuUsuario WHERE Usuario = " + AspTip + TxtLider + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Usuario Lider Não Cadastrado ...", vbInformation, "Atenção ! ! !"
            TxtLider.SetFocus
        End If
    End If
End Sub
Private Sub TxtSubstituto_GotFocus()
    TxtSubstituto.SelStart = 0
    TxtSubstituto.SelLength = Len(TxtSubstituto)
    TxtSubstituto.BackColor = &H80000016
End Sub
Private Sub TxtSubstituto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSubstituto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtSubstituto_LostFocus()
    TxtSubstituto.BackColor = &H80000005
    TxtSubstituto = Trim(TxtSubstituto)
    If TxtSubstituto <> "" Then
        SQL = "SELECT * FROM MnuUsuario WHERE Usuario = " + AspTip + TxtSubstituto + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Usuario Substituto Não Cadastrado ...", vbInformation, "Atenção ! ! !"
            TxtSubstituto.SetFocus
        End If
    End If
End Sub
Private Sub TxtSuplente_GotFocus()
    TxtSuplente.SelStart = 0
    TxtSuplente.SelLength = Len(TxtSuplente)
    TxtSuplente.BackColor = &H80000016
End Sub
Private Sub TxtSuplente_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSuplente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtSuplente_LostFocus()
    TxtSuplente.BackColor = &H80000005
    TxtSuplente = Trim(TxtSuplente)
    If TxtSuplente <> "" Then
        SQL = "SELECT * FROM MnuUsuario WHERE Usuario = " + AspTip + TxtSuplente + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Usuario Suplente Não Cadastrado ...", vbInformation, "Atenção ! ! !"
            TxtSuplente.SetFocus
        End If
    End If
End Sub
Private Sub TestaUsuario()
    SQL = "SELECT Usuario  FROM MnuUsuario WHERE Usuario NOT IN (SELECT USERNAME FROM ALL_USERS ) ORDER BY Usuario "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Ms = ""
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = Ms + "                   " + TblCons("Usuario") + Chr(13)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If Ms <> "" Then MsgBox Ms, vbExclamation, UCase("Usuario Não Cadastrado no Banco e Cadastrado no Sistema")
    SQL = "SELECT USERNAME FROM ALL_USERS "
    SQL = SQL + "WHERE "
    SQL = SQL + "USERNAME NOT IN (SELECT Usuario FROM MnuUsuario ) "
    SQL = SQL + "AND "
    SQL = SQL + "USERNAME NOT IN ('SYSTEM','SYS','WMSYS','MDSYS','OUTLN','DBSNMP') "
    SQL = SQL + "ORDER BY USERNAME "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Ms = ""
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = Ms + "                   " + TblCons("USERNAME") + Chr(13)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If Ms <> "" Then MsgBox Ms, vbExclamation, UCase("Usuario Não Cadastrado no Sistema e Cadastrado no Banco")
End Sub
