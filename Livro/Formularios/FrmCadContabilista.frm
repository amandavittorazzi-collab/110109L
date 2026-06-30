VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadContabilista 
   Caption         =   "Cadastro de Dados Contabilista/Diretor"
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
   Icon            =   "FrmCadContabilista.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   60
      TabIndex        =   25
      Top             =   420
      Width           =   11355
      Begin VB.PictureBox Picture1 
         Height          =   2295
         Left            =   7920
         Picture         =   "FrmCadContabilista.frx":030A
         ScaleHeight     =   2235
         ScaleWidth      =   2955
         TabIndex        =   55
         Top             =   360
         Width           =   3015
      End
      Begin VB.TextBox TxtCrcUf 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3600
         MaxLength       =   2
         TabIndex        =   4
         Top             =   1080
         Width           =   420
      End
      Begin VB.TextBox TxtCrcSequencial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6360
         MaxLength       =   11
         TabIndex        =   8
         ToolTipText     =   "Formato : UF/AAAA/SEQ - EX:SP/2014/001"
         Top             =   1440
         Width           =   1080
      End
      Begin VB.TextBox TxtCrcValidade 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3960
         MaxLength       =   11
         TabIndex        =   7
         Top             =   1440
         Width           =   1560
      End
      Begin VB.TextBox TxtQualificacaoDiretor 
         Height          =   315
         Left            =   1300
         MaxLength       =   50
         TabIndex        =   22
         Top             =   4680
         Width           =   3150
      End
      Begin VB.TextBox TxtQualificacaoCod 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6630
         MaxLength       =   3
         TabIndex        =   19
         Top             =   3960
         Width           =   820
      End
      Begin VB.TextBox TxtQualificacao 
         Height          =   315
         Left            =   1300
         MaxLength       =   50
         TabIndex        =   18
         Top             =   3960
         Width           =   3150
      End
      Begin VB.TextBox TxtEmail 
         Height          =   315
         Left            =   1300
         MaxLength       =   60
         TabIndex        =   17
         Top             =   3600
         Width           =   6160
      End
      Begin VB.TextBox TxtBairro 
         Height          =   315
         Left            =   1300
         MaxLength       =   50
         TabIndex        =   16
         Top             =   3240
         Width           =   6160
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   24
         Top             =   5150
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   210
         Left            =   7360
         TabIndex        =   45
         Top             =   5280
         Width           =   1000
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1300
         MaxLength       =   2
         TabIndex        =   0
         Top             =   360
         Width           =   420
      End
      Begin VB.TextBox TxtFax 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5010
         MaxLength       =   12
         TabIndex        =   10
         Top             =   1800
         Width           =   2430
      End
      Begin VB.TextBox TxtFone 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1300
         MaxLength       =   12
         TabIndex        =   9
         Top             =   1800
         Width           =   2390
      End
      Begin VB.TextBox TxtNomeDiretor 
         Height          =   315
         Left            =   1300
         MaxLength       =   50
         TabIndex        =   20
         Top             =   4320
         Width           =   3780
      End
      Begin VB.TextBox TxtNumero 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6520
         MaxLength       =   5
         TabIndex        =   14
         Top             =   2520
         Width           =   920
      End
      Begin VB.TextBox TxtEndereco 
         Height          =   315
         Left            =   1300
         MaxLength       =   50
         TabIndex        =   13
         Top             =   2520
         Width           =   5070
      End
      Begin VB.TextBox TxtCep 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1300
         MaxLength       =   8
         TabIndex        =   11
         Top             =   2160
         Width           =   1000
      End
      Begin VB.TextBox TxtCrc 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1300
         MaxLength       =   11
         TabIndex        =   6
         Top             =   1440
         Width           =   1560
      End
      Begin VB.TextBox TxtIeRg 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5490
         MaxLength       =   11
         TabIndex        =   5
         Top             =   1080
         Width           =   1950
      End
      Begin VB.TextBox TxtCnpjCpf 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1300
         MaxLength       =   11
         TabIndex        =   3
         Top             =   1080
         Width           =   1680
      End
      Begin VB.TextBox TxtContabilista 
         Height          =   315
         Left            =   1300
         MaxLength       =   50
         TabIndex        =   2
         Top             =   720
         Width           =   6120
      End
      Begin VB.TextBox TxtCpfDiretor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5760
         MaxLength       =   11
         TabIndex        =   21
         Top             =   4320
         Width           =   1710
      End
      Begin VB.TextBox TxtComplemento 
         Height          =   315
         Left            =   1300
         MaxLength       =   50
         TabIndex        =   15
         Top             =   2880
         Width           =   6160
      End
      Begin VB.TextBox TxtQualifCodDiretor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6630
         MaxLength       =   3
         TabIndex        =   23
         Top             =   4680
         Width           =   820
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   37
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadContabilista.frx":19AF
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   38
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadContabilista.frx":2101
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   39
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
         TabIndex        =   40
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadContabilista.frx":2853
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   41
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadContabilista.frx":2FA5
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10560
         Top             =   3960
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
         Left            =   10680
         Top             =   4560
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
               Picture         =   "FrmCadContabilista.frx":36F7
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadContabilista.frx":3A13
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadContabilista.frx":3D2F
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadContabilista.frx":404B
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadContabilista.frx":4927
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadContabilista.frx":4C43
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadContabilista.frx":5097
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadContabilista.frx":54EB
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadContabilista.frx":5807
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   42
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadContabilista.frx":5B21
      End
      Begin VB.Label LblCnpjCpf 
         AutoSize        =   -1  'True
         Caption         =   "&UF:"
         Height          =   210
         Index           =   1
         Left            =   3150
         TabIndex        =   54
         Top             =   1080
         Width           =   240
      End
      Begin VB.Label LblCrc 
         AutoSize        =   -1  'True
         Caption         =   "&Seq. Crc :"
         Height          =   210
         Index           =   2
         Left            =   5580
         TabIndex        =   53
         Top             =   1440
         Width           =   720
      End
      Begin VB.Label LblCrc 
         AutoSize        =   -1  'True
         Caption         =   "&Crc Validade :"
         Height          =   210
         Index           =   1
         Left            =   2880
         TabIndex        =   52
         Top             =   1440
         Width           =   1020
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "&Qualif. Diretor :"
         Height          =   210
         Left            =   120
         TabIndex        =   51
         Top             =   4680
         Width           =   1080
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "&Cod.Qualificacação :"
         Height          =   210
         Left            =   4995
         TabIndex        =   50
         Top             =   3960
         Width           =   1500
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Qual. Contador :"
         Height          =   210
         Left            =   120
         TabIndex        =   49
         Top             =   3960
         Width           =   1170
      End
      Begin VB.Label LblEmail 
         AutoSize        =   -1  'True
         Caption         =   "&Email :"
         Height          =   210
         Left            =   120
         TabIndex        =   48
         Top             =   3600
         Width           =   450
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Bairro :"
         Height          =   210
         Left            =   120
         TabIndex        =   47
         Top             =   3240
         Width           =   525
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "&Complemento :"
         Height          =   210
         Left            =   120
         TabIndex        =   46
         Top             =   2880
         Width           =   1050
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1755
         TabIndex        =   1
         Top             =   360
         Width           =   5670
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   315
         Left            =   120
         TabIndex        =   43
         Top             =   360
         Width           =   720
      End
      Begin VB.Label LblFax 
         AutoSize        =   -1  'True
         Caption         =   "&Fax :"
         Height          =   210
         Left            =   4470
         TabIndex        =   36
         Top             =   1800
         Width           =   360
      End
      Begin VB.Label LblFone 
         AutoSize        =   -1  'True
         Caption         =   "&Fone :"
         Height          =   210
         Left            =   120
         TabIndex        =   35
         Top             =   1800
         Width           =   450
      End
      Begin VB.Label LblDiretor 
         AutoSize        =   -1  'True
         Caption         =   "&Diretor :"
         Height          =   210
         Left            =   120
         TabIndex        =   34
         Top             =   4320
         Width           =   570
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Endereço :"
         Height          =   210
         Left            =   120
         TabIndex        =   33
         Top             =   2520
         Width           =   780
      End
      Begin VB.Label LblCepDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2445
         TabIndex        =   12
         Top             =   2160
         Width           =   5005
      End
      Begin VB.Label LblCep 
         AutoSize        =   -1  'True
         Caption         =   "&Cep :"
         Height          =   210
         Left            =   120
         TabIndex        =   32
         Top             =   2160
         Width           =   375
      End
      Begin VB.Label LblCrc 
         AutoSize        =   -1  'True
         Caption         =   "&Crc :"
         Height          =   210
         Index           =   0
         Left            =   120
         TabIndex        =   31
         Top             =   1440
         Width           =   345
      End
      Begin VB.Label LblIeRg 
         AutoSize        =   -1  'True
         Caption         =   "&Inscr.Est./Rg :"
         Height          =   210
         Left            =   4395
         TabIndex        =   30
         Top             =   1080
         Width           =   1005
      End
      Begin VB.Label LblCnpjCpf 
         AutoSize        =   -1  'True
         Caption         =   "&Cpf :"
         Height          =   210
         Index           =   0
         Left            =   120
         TabIndex        =   29
         Top             =   1080
         Width           =   345
      End
      Begin VB.Label LblContabilista 
         AutoSize        =   -1  'True
         Caption         =   "&Contabilista :"
         Height          =   210
         Left            =   120
         TabIndex        =   28
         Top             =   720
         Width           =   915
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "&Cpf :"
         Height          =   210
         Left            =   5280
         TabIndex        =   27
         Top             =   4320
         Width           =   345
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "&Cod.Qual Diretor :"
         Height          =   210
         Left            =   5280
         TabIndex        =   26
         Top             =   4680
         Width           =   1275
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
            Object.Width           =   1e-4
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
Attribute VB_Name = "FrmCadContabilista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblContContador As Recordset
Dim TblContContadorAux As Recordset
Dim Empresa As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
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
    OptEmpresa.Visible = False
    OptEmpresa.Value = False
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
    TxtEmpresa.Enabled = True
    TxtContabilista.Enabled = True
    TxtCNPJCPF.Enabled = True
    TxtNomeDiretor.Enabled = True
    TxtCpfDiretor.Enabled = True
    TxtIeRg.Enabled = True
    TxtCrc.Enabled = True
    TxtCep.Enabled = True
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtComplemento.Enabled = True
    TxtBairro.Enabled = True
    TxtFone.Enabled = True
    TxtFax.Enabled = True
    TxtQualificacao.Enabled = True
    TxtQualificacaoCod.Enabled = True
    TxtEMail.Enabled = True
    TxtQualificacaoDiretor.Enabled = True
    TxtQualifCodDiretor.Enabled = True
    TxtCrcValidade.Enabled = True
    TxtCrcSequencial.Enabled = True
    TxtCrcUf.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEmpresa.Enabled = False
    TxtContabilista.Enabled = False
    TxtCNPJCPF.Enabled = False
    TxtNomeDiretor.Enabled = False
    TxtCpfDiretor.Enabled = False
    TxtIeRg.Enabled = False
    TxtCrc.Enabled = False
    TxtCep.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtComplemento.Enabled = False
    TxtBairro.Enabled = False
    TxtFone.Enabled = False
    TxtFax.Enabled = False
    TxtQualificacao.Enabled = False
    TxtQualificacaoCod.Enabled = False
    TxtEMail.Enabled = False
    TxtQualificacaoDiretor.Enabled = False
    TxtQualifCodDiretor.Enabled = False
    TxtCrcValidade.Enabled = False
    TxtCrcSequencial.Enabled = False
    TxtCrcUf.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TblContContador("Empresa"))
    Set TblContContadorAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContContadorAux("Empresa"))) Then TxtEmpresa = Trim(TblContContadorAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContContadorAux("Contabilista"))) Then TxtContabilista = Trim(TblContContadorAux("Contabilista")) Else TxtContabilista = ""
    If Not (IsNull(TblContContadorAux("CnpjCpf"))) Then TxtCNPJCPF = Trim(TblContContadorAux("CnpjCpf")) Else TxtCNPJCPF = ""
    If Not (IsNull(TblContContadorAux("NomeDiretor"))) Then TxtNomeDiretor = Trim(TblContContadorAux("NomeDiretor")) Else TxtNomeDiretor = ""
    If Not (IsNull(TblContContadorAux("CpfDiretor"))) Then TxtCpfDiretor = Trim(TblContContadorAux("CpfDiretor")) Else TxtCpfDiretor = ""
    If Not (IsNull(TblContContadorAux("IeRg"))) Then TxtIeRg = Trim(TblContContadorAux("IeRg")) Else TxtIeRg = ""
    If Not (IsNull(TblContContadorAux("Crc"))) Then TxtCrc = Trim(TblContContadorAux("Crc")) Else TxtCrc = ""
    If Not (IsNull(TblContContadorAux("Cep"))) Then TxtCep = Trim(TblContContadorAux("Cep")) Else TxtCep = ""
    If Not (IsNull(TblContContadorAux("Endereco"))) Then TxtEndereco = Trim(TblContContadorAux("Endereco")) Else TxtEndereco = ""
    If Not (IsNull(TblContContadorAux("Numero"))) Then TxtNumero = Trim(TblContContadorAux("Numero")) Else TxtNumero = ""
    If Not (IsNull(TblContContadorAux("Complemento"))) Then TxtComplemento = Trim(TblContContadorAux("Complemento")) Else TxtComplemento = ""
    If Not (IsNull(TblContContadorAux("Bairro"))) Then TxtBairro = Trim(TblContContadorAux("Bairro")) Else TxtBairro = ""
    If Not (IsNull(TblContContadorAux("Fone"))) Then TxtFone = Trim(TblContContadorAux("Fone")) Else TxtFone = ""
    If Not (IsNull(TblContContadorAux("Fax"))) Then TxtFax = Trim(TblContContadorAux("Fax")) Else TxtFax = ""
    If Not (IsNull(TblContContadorAux("Qualificacao"))) Then TxtQualificacao = Trim(TblContContadorAux("Qualificacao")) Else TxtQualificacao = ""
    If Not (IsNull(TblContContadorAux("QualificacaoCod"))) Then TxtQualificacaoCod = Trim(TblContContadorAux("QualificacaoCod")) Else TxtQualificacaoCod = ""
    If Not (IsNull(TblContContadorAux("Email"))) Then TxtEMail = Trim(TblContContadorAux("Email")) Else TxtEMail = ""
    If Not (IsNull(TblContContadorAux("FuncaoDiretor"))) Then TxtQualificacaoDiretor = Trim(TblContContadorAux("FuncaoDiretor")) Else TxtQualificacaoDiretor = ""
    If Not (IsNull(TblContContadorAux("QualifCodDiretor"))) Then TxtQualifCodDiretor = Trim(TblContContadorAux("QualifCodDiretor")) Else TxtQualifCodDiretor = ""
    If Not (IsNull(TblContContadorAux("CrcValidade"))) Then TxtCrcValidade = Trim(TblContContadorAux("CrcValidade")) Else TxtCrcValidade = ""
    If Not (IsNull(TblContContadorAux("Sequencial"))) Then TxtCrcSequencial = Trim(TblContContadorAux("Sequencial")) Else TxtCrcSequencial = ""
    If Not (IsNull(TblContContadorAux("CrcUf"))) Then TxtCrcUf = Trim(TblContContadorAux("CrcUf")) Else TxtCrcUf = ""
    DescricaoEmpresa
    DescricaoCep
    Empresa = TxtEmpresa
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    'NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblWorkEmp("Empresa"): CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Contabilista": CpoTxt(NCpo) = TxtContabilista: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "CnpjCpf": CpoTxt(NCpo) = TxtCNPJCPF: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "NomeDiretor": CpoTxt(NCpo) = TxtNomeDiretor: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "CpfDiretor": CpoTxt(NCpo) = TxtCpfDiretor: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "IeRg": CpoTxt(NCpo) = TxtIeRg: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "Crc": CpoTxt(NCpo) = TxtCrc: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cep": CpoTxt(NCpo) = TxtCep: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Endereco": CpoTxt(NCpo) = TxtEndereco: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Numero": CpoTxt(NCpo) = TxtNumero: CpoMas(NCpo) = "A5"
    NCpo = NCpo + 1: Cpo(NCpo) = "Complemento": CpoTxt(NCpo) = TxtComplemento: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Bairro": CpoTxt(NCpo) = TxtBairro: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fone": CpoTxt(NCpo) = TxtFone: CpoMas(NCpo) = "A12"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fax": CpoTxt(NCpo) = TxtFax: CpoMas(NCpo) = "A12"
    NCpo = NCpo + 1: Cpo(NCpo) = "Qualificacao": CpoTxt(NCpo) = TxtQualificacao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualificacaoCod": CpoTxt(NCpo) = TxtQualificacaoCod: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Email": CpoTxt(NCpo) = TxtEMail: CpoMas(NCpo) = "A60"
    '***********Alterado Renato 14/07/2011*******************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "FuncaoDiretor": CpoTxt(NCpo) = TxtQualificacaoDiretor: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualifCodDiretor": CpoTxt(NCpo) = TxtQualifCodDiretor: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcValidade": CpoTxt(NCpo) = TxtCrcValidade: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sequencial": CpoTxt(NCpo) = TxtCrcSequencial: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrcUf": CpoTxt(NCpo) = TxtCrcUf: CpoMas(NCpo) = "A2"
    Screen.MousePointer = vbHourglass
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE ContContador WHERE Empresa = " + MSqlStr(TxtEmpresa)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '*********************** MULTIUSUARIO ***************************
        SQL = " SELECT Max(Empresa) FROM ContContador"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxEmpresa = 0
        If Not (TblCons.EOF) Then MaxEmpresa = TblCons(0)
        Set TblCons = Nothing
        '****************************************************************
        Mult = False
10
        SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TxtEmpresa)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtEmpresa) < Val(MaxEmpresa) Then TxtEmpresa = MaxEmpresa
            TxtEmpresa = CStr(Val(TxtEmpresa) + 1)
            MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
            CpoTxt(1) = TxtEmpresa
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO ContContador(" + Chr(13)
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
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção"
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContContador SET " + Chr(13)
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
        SQL = SQL + Chr(13) + " WHERE Empresa = " + MSqlStr(TxtEmpresa)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção"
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
    TxtEmpresa = ""
    LblEmpresaDescricao = ""
    TxtContabilista = ""
    TxtCNPJCPF = ""
    TxtNomeDiretor = ""
    TxtCpfDiretor = ""
    TxtIeRg = ""
    TxtCrc = ""
    TxtCep = ""
    LblCepDescricao = ""
    TxtEndereco = ""
    TxtNumero = ""
    TxtComplemento = ""
    TxtBairro = ""
    TxtFone = ""
    TxtFax = ""
    TxtEMail = ""
    TxtQualificacaoDiretor = ""
    TxtQualifCodDiretor = ""
    TxtQualificacao = ""
    TxtQualificacaoCod = ""
    TxtCrcValidade = ""
    TxtCrcSequencial = ""
    TxtCrcUf = ""
    FocoPoint = False
    TxtEmpresa.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    '*****************************************************************************************************************************
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtContabilista = "" Then TxtContabilista.SetFocus: Exit Sub
    If TxtCNPJCPF = "" Then TxtCNPJCPF.SetFocus: Exit Sub
    If TxtNomeDiretor = "" Then TxtNomeDiretor.SetFocus: Exit Sub
    If TxtCpfDiretor = "" Then TxtCpfDiretor.SetFocus: Exit Sub
    If TxtIeRg = "" Then TxtIeRg.SetFocus: Exit Sub
    If TxtCrc = "" Then TxtCrc.SetFocus: Exit Sub
    If TxtCep = "" Then TxtCep.SetFocus: Exit Sub
    If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
    If TxtNumero = "" Then TxtNumero.SetFocus: Exit Sub
    If TxtComplemento = "" Then TxtComplemento.SetFocus: Exit Sub
    If TxtBairro = "" Then TxtBairro.SetFocus: Exit Sub
    If TxtFone = "" Then TxtFone.SetFocus: Exit Sub
    If TxtFax = "" Then TxtFax.SetFocus: Exit Sub
    If TxtQualificacao = "" Then TxtQualificacao.SetFocus: Exit Sub
    If TxtQualificacaoCod = "" Then TxtQualificacaoCod.SetFocus: Exit Sub
    If TxtEMail = "" Then TxtEMail.SetFocus: Exit Sub
    If TxtQualificacaoDiretor = "" Then TxtQualificacaoDiretor.SetFocus: Exit Sub
    If TxtQualifCodDiretor = "" Then TxtQualifCodDiretor.SetFocus: Exit Sub
    If TxtCrcValidade = "" Then TxtCrcValidade.SetFocus: Exit Sub
    If TxtCrcSequencial = "" Then TxtCrcSequencial.SetFocus: Exit Sub
    If TxtCrcUf = "" Then TxtCrcUf.SetFocus: Exit Sub
    '*****************************************************************************************************************************
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContContador"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Empresa FROM ContContador ORDER BY Empresa"
    Set TblContContador = AbreTabela.SqlSELECT(SQL)
    TblContContador.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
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
        OptEmpresa.Visible = True
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptEmpresa.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContContador.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de Dados do Contabilista/Diretor"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadContabilista.Show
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
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção")
    If Msg = vbYes Then
        If Empresa <> TxtEmpresa Then
            SQL = " SELECT Empresa FROM ContContador WHERE Empresa = " + MSqlStr(TxtEmpresa)
            Set TblContContador = AbreTabela.SqlSELECT(SQL)
            If Not (TblContContador.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção"
                TxtEmpresa.SetFocus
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
    'OptCodigo_Click
    'Proximo.SetFocus
    Exit Sub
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
    TxtEmpresa.SetFocus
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
    TblContContador.MoveFirst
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
    If TblContContador.BOF Then Exit Sub
    TblContContador.MovePrevious
    If TblContContador.BOF Then Exit Sub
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
    If TblContContador.EOF Then Exit Sub
    TblContContador.MoveNext
    If TblContContador.EOF Then Exit Sub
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
Private Sub TxtContabilista_GotFocus()
    TxtContabilista.SelStart = 0
    TxtContabilista.SelLength = Len(TxtContabilista)
    TxtContabilista.BackColor = &H80000016
End Sub
Private Sub TxtContabilista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContabilista_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContabilista_LostFocus()
    TxtContabilista.BackColor = &H80000005
End Sub
Private Sub TxtCep_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCep.SelStart = 0
    TxtCep.SelLength = Len(TxtCep)
    TxtCep.BackColor = &H80000016
End Sub
Private Sub TxtCep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCep = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCep
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCep_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCep_LostFocus()
    TxtCep.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        TxtCep = PFormat(TxtCep, "########")
        DescricaoCep
    End If
End Sub
Private Sub DescricaoCep()
    If TxtCep = "" Then Exit Sub
    On Error Resume Next
    CepPadrao = TxtCep: VerCepPadrao
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And TxtEndereco = "" Then TxtEndereco = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) And TxtBairro = "" Then TxtBairro = TblCons("Bairro")
    Else
        LblCepDescricao.Caption = ""
        If TxtCep <> "" Then
            MsgBox "Cep Não Cadastrado", vbExclamation, "Atenção"
            TxtCep = ""
            TxtCep.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEmpresa_GotFocus()
    If Opcao = "" Then Exit Sub
    TxtEmpresa = TblWorkEmp("Empresa")
    MensStatusBar "[F1]-Grid   [F5]-Contabilista"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyF5 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadContabilista.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0:  TxtContabilista.SetFocus: Exit Sub
    If KeyAscii = Asc("P") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
        DescricaoEmpresa
    End If
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtEmpresa = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtEmpresa = "" Then Exit Sub
    If Left(TxtEmpresa, 1) <> "P" Then MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Empresa não Cadastrada", vbInformation, "Atenção"
        Limpa_Campos
        TxtEmpresa.SetFocus
        Exit Sub
    End If
    LblEmpresaDescricao = TblCons("Nome")
    Set TblCons = Nothing
    SQL = "SELECT Empresa FROM ContContador WHERE Empresa = " + MSqlStr(TxtEmpresa)
    Set TblContContador = AbreTabela.SqlSELECT(SQL)
    If Not (TblContContador.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
            Limpa_Campos
            TxtEmpresa.SetFocus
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção"
            TxtEmpresa.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub DescricaoEmpresa()
    If TxtEmpresa = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrada", vbExclamation, "Atenção"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtFax_GotFocus()
    TxtFax.SelStart = 0
    TxtFax.SelLength = Len(TxtFax)
    TxtFax.BackColor = &H80000016
End Sub
Private Sub TxtFax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFax_LostFocus()
    TxtFax.BackColor = &H80000005
End Sub
Private Sub TxtEmail_GotFocus()
    TxtEMail.SelStart = 0
    TxtEMail.SelLength = Len(TxtEMail)
    TxtEMail.BackColor = &H80000016
End Sub
Private Sub TxtEmail_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmail_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(LCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmail_LostFocus()
    TxtEMail.BackColor = &H80000005
End Sub
Private Sub TxtNumero_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
    TxtNumero.BackColor = &H80000016
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtNumero = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtNumero
        FrmGridNumero.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
    MensStatusBar ""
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComplemento_LostFocus()
    TxtComplemento.BackColor = &H80000005
End Sub
Private Sub TxtQualifCodDiretor_GotFocus()
    TxtQualifCodDiretor.SelStart = 0
    TxtQualifCodDiretor.SelLength = Len(TxtQualifCodDiretor)
    TxtQualifCodDiretor.BackColor = &H80000016
End Sub
Private Sub TxtQualifCodDiretor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualifCodDiretor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    '    If KeyAscii = 13 Then
    '        KeyAscii = 0
    '        SendKeys "{TAB}"
    '        Exit Sub
    '    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
End Sub
Private Sub TxtQualifCodDiretor_LostFocus()
    TxtQualifCodDiretor.BackColor = &H80000005
End Sub
Private Sub TxtQualificacao_GotFocus()
    TxtQualificacao.SelStart = 0
    TxtQualificacao.SelLength = Len(TxtQualificacao)
    TxtQualificacao.BackColor = &H80000016
End Sub
Private Sub TxtQualificacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualificacao_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualificacao_LostFocus()
    TxtQualificacao.BackColor = &H80000005
End Sub
Private Sub TxtQualificacaocod_GotFocus()
    TxtQualificacaoCod.SelStart = 0
    TxtQualificacaoCod.SelLength = Len(TxtQualificacaoCod)
    TxtQualificacaoCod.BackColor = &H80000016
End Sub
Private Sub TxtQualificacaocod_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualificacaocod_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualificacaocod_LostFocus()
    TxtQualificacaoCod.BackColor = &H80000005
End Sub
Private Sub TxtNomeDiretor_GotFocus()
    TxtNomeDiretor.SelStart = 0
    TxtNomeDiretor.SelLength = Len(TxtNomeDiretor)
    TxtNomeDiretor.BackColor = &H80000016
End Sub
Private Sub TxtNomeDiretor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeDiretor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNomeDiretor_LostFocus()
    TxtNomeDiretor.BackColor = &H80000005
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    TxtCNPJCPF.SelStart = 0
    TxtCNPJCPF.SelLength = Len(TxtCNPJCPF)
    TxtCNPJCPF.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    TxtCNPJCPF.BackColor = &H80000005
    If Len(TxtCNPJCPF) <> 0 Then
        TxtCNPJCPF = PFormat(TxtCNPJCPF, "{###########}")
    End If
End Sub
Private Sub TxtCpfDiretor_GotFocus()
    TxtCpfDiretor.SelStart = 0
    TxtCpfDiretor.SelLength = Len(TxtCpfDiretor)
    TxtCpfDiretor.BackColor = &H80000016
End Sub
Private Sub TxtCpfDiretor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCpfDiretor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCpfDiretor_LostFocus()
    TxtCpfDiretor.BackColor = &H80000005
    If Len(TxtCpfDiretor) <> 0 Then
        TxtCpfDiretor = PFormat(TxtCpfDiretor, "{###########}")
    End If
End Sub
Private Sub TxtIeRg_GotFocus()
    TxtIeRg.SelStart = 0
    TxtIeRg.SelLength = Len(TxtIeRg)
    TxtIeRg.BackColor = &H80000016
End Sub
Private Sub TxtIeRg_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIeRg_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIeRg_LostFocus()
    TxtIeRg.BackColor = &H80000005
End Sub
Private Sub TxtCrc_GotFocus()
    TxtCrc.SelStart = 0
    TxtCrc.SelLength = Len(TxtCrc)
    TxtCrc.BackColor = &H80000016
End Sub
Private Sub TxtCrc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrc_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrc_LostFocus()
    TxtCrc.BackColor = &H80000005
End Sub
Private Sub TxtQualificacaoDiretor_GotFocus()
    TxtQualificacaoDiretor.SelStart = 0
    TxtQualificacaoDiretor.SelLength = Len(TxtQualificacaoDiretor)
    TxtQualificacaoDiretor.BackColor = &H80000016
End Sub
Private Sub TxtQualificacaoDiretor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualificacaoDiretor_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualificacaoDiretor_LostFocus()
    TxtQualificacaoDiretor.BackColor = &H80000005
End Sub
Private Sub Ultimo_Click()
    On Error Resume Next
    TblContContador.MoveLast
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
    Navega.SelStart = TblContContador.AbsolutePosition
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
    TblContContador.MoveFirst
    TblContContador.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub TxtFone_GotFocus()
    TxtFone.SelStart = 0
    TxtFone.SelLength = Len(TxtFone)
    TxtFone.BackColor = &H80000016
End Sub
Private Sub TxtFone_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFone_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFone_LostFocus()
    TxtFone.BackColor = &H80000005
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtCrcValidade_GotFocus()
    TxtCrcValidade.SelStart = 0
    TxtCrcValidade.SelLength = Len(TxtCrcValidade)
    TxtCrcValidade.BackColor = &H80000016
End Sub
Private Sub TxtCrcValidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrcValidade_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrcValidade_LostFocus()
    TxtCrcValidade.BackColor = &H80000005
    If Len(TxtCrcValidade) <> 0 Then
        TxtCrcValidade = MFormat(TxtCrcValidade, "##/##/####")
    End If
End Sub
Private Sub TxtCrcSequencial_GotFocus()
    TxtCrcSequencial.SelStart = 0
    TxtCrcSequencial.SelLength = Len(TxtCrcSequencial)
    TxtCrcSequencial.BackColor = &H80000016
End Sub
Private Sub TxtCrcSequencial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrcSequencial_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Then KeyAscii = 0: Exit Sub
    If KeyAscii > Asc("9") And KeyAscii < Asc("A") Then KeyAscii = 0: Exit Sub
    If KeyAscii > Asc("Z") Then KeyAscii = 0: Exit Sub
    If (KeyAscii >= Asc("0") And KeyAscii <= Asc("9")) Or (KeyAscii >= Asc("A") And KeyAscii <= Asc("Z")) Then: Exit Sub
End Sub
Private Sub TxtCrcSequencial_LostFocus()
    TxtCrcSequencial.BackColor = &H80000005
    If Len(TxtCrcSequencial) <> 0 Then
        Set Foco = Me.TxtCrcSequencial
        TxtCrcSequencial = Left(TxtCrcSequencial, 2) + MFormat(Right(TxtCrcSequencial, 7), "/####/###")
    End If
End Sub
Private Sub TxtCrcUf_GotFocus()
    TxtCrcUf.SelStart = 0
    TxtCrcUf.SelLength = Len(TxtCrcUf)
    TxtCrcUf.BackColor = &H80000016
End Sub
Private Sub TxtCrcUf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrcUf_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrcUf_LostFocus()
    TxtCrcUf.BackColor = &H80000005
    If Vinculo_UF(TxtCrcUf) = False And TxtCrcUf.Enabled = True Then
        MsgBox "UF Inválido", vbExclamation, "Atenção"
        TxtCrcUf.SetFocus
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
