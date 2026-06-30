VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivDepartamento 
   Caption         =   "Cadastro de Decretos e  Departamentos Físcais"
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
   Icon            =   "FrmLivDepartamento.frx":0000
   KeyPreview      =   -1  'True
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
      Begin VB.TextBox TxtTipoMovimento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4485
         MaxLength       =   3
         TabIndex        =   18
         Top             =   3210
         Width           =   580
      End
      Begin VB.TextBox TxtIcmsSituacao 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4485
         MaxLength       =   2
         TabIndex        =   16
         Top             =   2010
         Width           =   420
      End
      Begin VB.TextBox TxtIpiSituacao 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4485
         MaxLength       =   2
         TabIndex        =   17
         Top             =   2610
         Width           =   420
      End
      Begin VB.TextBox TxtChave 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   360
         Left            =   1500
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   4
         Top             =   1030
         Width           =   2040
      End
      Begin VB.TextBox TxtDepartamento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1500
         MaxLength       =   4
         TabIndex        =   1
         Top             =   700
         Width           =   480
      End
      Begin VB.TextBox TxtUf 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2340
         MaxLength       =   2
         TabIndex        =   2
         Top             =   700
         Width           =   420
      End
      Begin VB.TextBox TxtCfop 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3320
         MaxLength       =   4
         TabIndex        =   3
         Top             =   700
         Width           =   480
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   285
         Left            =   1500
         MaxLength       =   30
         TabIndex        =   5
         Top             =   1410
         Width           =   3600
      End
      Begin VB.TextBox TxtIcmsBase 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   11
         TabIndex        =   6
         Top             =   1710
         Width           =   1320
      End
      Begin VB.TextBox TxtIcmsAliquota 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   11
         TabIndex        =   7
         Top             =   2010
         Width           =   1320
      End
      Begin VB.TextBox TxtIcmsIsenta 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   11
         TabIndex        =   8
         Top             =   2310
         Width           =   1320
      End
      Begin VB.TextBox TxtIcmsOutras 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   11
         TabIndex        =   9
         Top             =   2610
         Width           =   1320
      End
      Begin VB.TextBox TxtIpiBase 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   11
         TabIndex        =   10
         Top             =   2910
         Width           =   1320
      End
      Begin VB.TextBox TxtIpiAliquota 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   11
         TabIndex        =   11
         Top             =   3210
         Width           =   1320
      End
      Begin VB.TextBox TxtIpiIsenta 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   11
         TabIndex        =   12
         Top             =   3510
         Width           =   1320
      End
      Begin VB.TextBox TxtIpiOutras 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   11
         TabIndex        =   13
         Top             =   3810
         Width           =   1320
      End
      Begin VB.TextBox TxtDecreto 
         Height          =   570
         Left            =   1500
         MaxLength       =   255
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   14
         Top             =   4110
         Width           =   8000
      End
      Begin VB.TextBox TxtIpiCF 
         Height          =   285
         Left            =   2100
         MaxLength       =   15
         TabIndex        =   15
         Top             =   4680
         Width           =   1800
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   19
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
         TabIndex        =   42
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivDepartamento.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   43
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivDepartamento.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   44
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
         TabIndex        =   45
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivDepartamento.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   46
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivDepartamento.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   47
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivDepartamento.frx":2052
      End
      Begin VB.OptionButton OptChave 
         Caption         =   "Chave"
         Height          =   195
         Left            =   5535
         TabIndex        =   48
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptCfop 
         Caption         =   "Cfop"
         Height          =   195
         Left            =   7360
         TabIndex        =   49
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
               Picture         =   "FrmLivDepartamento.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivDepartamento.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivDepartamento.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivDepartamento.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivDepartamento.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivDepartamento.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivDepartamento.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivDepartamento.frx":43E0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   51
         ToolTipText     =   "EFETIVAR"
         Top             =   4500
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivDepartamento.frx":46FC
      End
      Begin VB.Label LblTipoMovimentoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5055
         TabIndex        =   41
         Top             =   3210
         Width           =   4500
      End
      Begin VB.Label LblTipo 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Movimento :"
         Height          =   195
         Left            =   3180
         TabIndex        =   40
         Top             =   3210
         Width           =   1230
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "<<--- ST / TS / TR / IS / OU / RI / RO / DF"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   210
         Left            =   5010
         TabIndex        =   37
         Top             =   2010
         Width           =   2925
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Icms Situação :"
         Height          =   195
         Left            =   3180
         TabIndex        =   36
         Top             =   2010
         Width           =   1095
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Ipi Situação :"
         Height          =   195
         Left            =   3180
         TabIndex        =   38
         Top             =   2610
         Width           =   930
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "<<--- ST / TR / IS / OU "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   5010
         TabIndex        =   39
         Top             =   2610
         Width           =   2100
      End
      Begin VB.Label LblChave 
         AutoSize        =   -1  'True
         Caption         =   "&Chave :"
         Height          =   195
         Left            =   180
         TabIndex        =   24
         Top             =   1030
         Width           =   555
      End
      Begin VB.Label LblDepartamento 
         AutoSize        =   -1  'True
         Caption         =   "&Departamento :"
         Height          =   195
         Left            =   180
         TabIndex        =   20
         Top             =   700
         Width           =   1095
      End
      Begin VB.Label LblUf 
         AutoSize        =   -1  'True
         Caption         =   "&Uf :"
         Height          =   195
         Left            =   2050
         TabIndex        =   21
         Top             =   700
         Width           =   255
      End
      Begin VB.Label LblCfop 
         AutoSize        =   -1  'True
         Caption         =   "&Cfop :"
         Height          =   195
         Left            =   2850
         TabIndex        =   22
         Top             =   700
         Width           =   420
      End
      Begin VB.Label LblCfopDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3800
         TabIndex        =   23
         Top             =   700
         Width           =   5895
      End
      Begin VB.Label LblDescrição 
         AutoSize        =   -1  'True
         Caption         =   "&Descrição :"
         Height          =   195
         Left            =   180
         TabIndex        =   25
         Top             =   1410
         Width           =   810
      End
      Begin VB.Label LblIcmsBase 
         AutoSize        =   -1  'True
         Caption         =   "&Icms Base :"
         Height          =   195
         Left            =   180
         TabIndex        =   26
         Top             =   1710
         Width           =   825
      End
      Begin VB.Label LblIcmsAliquota 
         AutoSize        =   -1  'True
         Caption         =   "&Icms Aliquota :"
         Height          =   195
         Left            =   180
         TabIndex        =   27
         Top             =   2010
         Width           =   1035
      End
      Begin VB.Label LblIcmsIsenta 
         AutoSize        =   -1  'True
         Caption         =   "&Icms Isenta :"
         Height          =   195
         Left            =   180
         TabIndex        =   28
         Top             =   2310
         Width           =   900
      End
      Begin VB.Label LblIcmsOutras 
         AutoSize        =   -1  'True
         Caption         =   "&Icms Outras :"
         Height          =   195
         Left            =   180
         TabIndex        =   29
         Top             =   2610
         Width           =   930
      End
      Begin VB.Label LblIpiBase 
         AutoSize        =   -1  'True
         Caption         =   "&Ipi Base :"
         Height          =   195
         Left            =   180
         TabIndex        =   30
         Top             =   2910
         Width           =   660
      End
      Begin VB.Label LblIpiAliquota 
         AutoSize        =   -1  'True
         Caption         =   "&Ipi Aliquota :"
         Height          =   195
         Left            =   180
         TabIndex        =   31
         Top             =   3210
         Width           =   870
      End
      Begin VB.Label LblIpiIsenta 
         AutoSize        =   -1  'True
         Caption         =   "&Ipi Isenta :"
         Height          =   195
         Left            =   180
         TabIndex        =   32
         Top             =   3510
         Width           =   735
      End
      Begin VB.Label LblIpiOutras 
         AutoSize        =   -1  'True
         Caption         =   "&Ipi Outras :"
         Height          =   195
         Left            =   180
         TabIndex        =   33
         Top             =   3810
         Width           =   765
      End
      Begin VB.Label LblDecreto 
         AutoSize        =   -1  'True
         Caption         =   "&Decreto :"
         Height          =   195
         Left            =   165
         TabIndex        =   34
         Top             =   4110
         Width           =   660
      End
      Begin VB.Label LblIpiCF 
         AutoSize        =   -1  'True
         Caption         =   "Código da TIPI p/ a DIP :"
         Height          =   195
         Left            =   165
         TabIndex        =   35
         Top             =   4720
         Width           =   1815
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   50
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
Attribute VB_Name = "FrmLivDepartamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblLivDepartamento As Recordset
Dim TblLivDepartamentoAux As Recordset
Dim Chave As String
Private ToolTip As cTooltip
Private Sub Form_Load()
    ServerOk = "OK"
    '********************************************* TOOLTIPMULTIPLAS LINHAS ******************************************************
    Dim ToolTipFont As New StdFont
    ToolTipFont.Name = "Courier New"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 550       ' IN Pixels
        .VisibleTime = 10000  ' IN Milliseconds, 2000 = 2 seconds
        .DelayTime = 500      ' IN Milliseconds
        .AddControl TxtIcmsSituacao, "ST=Subs.Tributaria" + vbCrLf + "TR=Tributado" + vbCrLf + "IS=Isento" + vbCrLf + "OU=Outras" + vbCrLf + "RI=Reduzido Isento" + vbCrLf + "RO=Reduzido Outras" + vbCrLf + "DF=Diferido"
        .AddControl TxtIpiSituacao, "ST=Subs.Tributaria" + vbCrLf + "TR=Tributado" + vbCrLf + "IS=Isento" + vbCrLf + "OU=Outras"
        .AddControl TxtTipoMovimento, "Tipo de Movimento a ser Carregado na Contabilidade e nos Livros Fiscais." + vbCrLf + "Informar : [000] para assumir o Lançado na Movimentação de GEMS e Pedidos." + vbCrLf + "OBS : Assumirá o Tipo Vinculado (SE EXISTIR) quando zerado."
        Set .Font = ToolTipFont
    End With
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    ToolTip.Destroy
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
    OptChave.Visible = False
    OptCfop.Visible = False
    OptChave.Value = False
    OptCfop.Value = False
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
    TxtChave.Enabled = True
    TxtDepartamento.Enabled = True
    TxtUf.Enabled = True
    TxtCfop.Enabled = True
    TxtDescricao.Enabled = True
    TxtIcmsBase.Enabled = True
    TxtIcmsAliquota.Enabled = True
    TxtIcmsIsenta.Enabled = True
    TxtIcmsOutras.Enabled = True
    TxtIpiBase.Enabled = True
    TxtIpiAliquota.Enabled = True
    TxtIpiIsenta.Enabled = True
    TxtIpiOutras.Enabled = True
    TxtDecreto.Enabled = True
    TxtIpiCF.Enabled = True
    TxtIcmsSituacao.Enabled = True
    TxtIpiSituacao.Enabled = True
    TxtTipoMovimento.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtChave.Enabled = False
    TxtDepartamento.Enabled = False
    TxtUf.Enabled = False
    TxtCfop.Enabled = False
    TxtDescricao.Enabled = False
    TxtIcmsBase.Enabled = False
    TxtIcmsAliquota.Enabled = False
    TxtIcmsIsenta.Enabled = False
    TxtIcmsOutras.Enabled = False
    TxtIpiBase.Enabled = False
    TxtIpiAliquota.Enabled = False
    TxtIpiIsenta.Enabled = False
    TxtIpiOutras.Enabled = False
    TxtDecreto.Enabled = False
    TxtIpiCF.Enabled = False
    TxtIcmsSituacao.Enabled = False
    TxtIpiSituacao.Enabled = False
    TxtTipoMovimento.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(TblLivDepartamento("Chave"))
    Set TblLivDepartamentoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivDepartamentoAux("Chave"))) Then TxtChave = Trim(TblLivDepartamentoAux("Chave")) Else TxtChave = ""
    If Not (IsNull(TblLivDepartamentoAux("Departamento"))) Then TxtDepartamento = Trim(TblLivDepartamentoAux("Departamento")) Else TxtDepartamento = ""
    If Not (IsNull(TblLivDepartamentoAux("Uf"))) Then TxtUf = Trim(TblLivDepartamentoAux("Uf")) Else TxtUf = ""
    If Not (IsNull(TblLivDepartamentoAux("Cfop"))) Then TxtCfop = Trim(TblLivDepartamentoAux("Cfop")) Else TxtCfop = ""
    If Not (IsNull(TblLivDepartamentoAux("Descricao"))) Then TxtDescricao = Trim(TblLivDepartamentoAux("Descricao")) Else TxtDescricao = ""
    If Not (IsNull(TblLivDepartamentoAux("IcmsBase"))) Then MascTip = "999999#,###": MascCpo = TblLivDepartamentoAux("IcmsBase"): Mascara: TxtIcmsBase = MascRet
    If Not (IsNull(TblLivDepartamentoAux("IcmsAliquota"))) Then MascTip = "999999#,###": MascCpo = TblLivDepartamentoAux("IcmsAliquota"): Mascara: TxtIcmsAliquota = MascRet
    If Not (IsNull(TblLivDepartamentoAux("IcmsIsenta"))) Then MascTip = "999999#,###": MascCpo = TblLivDepartamentoAux("IcmsIsenta"): Mascara: TxtIcmsIsenta = MascRet
    If Not (IsNull(TblLivDepartamentoAux("IcmsOutras"))) Then MascTip = "999999#,###": MascCpo = TblLivDepartamentoAux("IcmsOutras"): Mascara: TxtIcmsOutras = MascRet
    If Not (IsNull(TblLivDepartamentoAux("IpiBase"))) Then MascTip = "999999#,###": MascCpo = TblLivDepartamentoAux("IpiBase"): Mascara: TxtIpiBase = MascRet
    If Not (IsNull(TblLivDepartamentoAux("IpiAliquota"))) Then MascTip = "999999#,###": MascCpo = TblLivDepartamentoAux("IpiAliquota"): Mascara: TxtIpiAliquota = MascRet
    If Not (IsNull(TblLivDepartamentoAux("IpiIsenta"))) Then MascTip = "999999#,###": MascCpo = TblLivDepartamentoAux("IpiIsenta"): Mascara: TxtIpiIsenta = MascRet
    If Not (IsNull(TblLivDepartamentoAux("IpiOutras"))) Then MascTip = "999999#,###": MascCpo = TblLivDepartamentoAux("IpiOutras"): Mascara: TxtIpiOutras = MascRet
    If Not (IsNull(TblLivDepartamentoAux("Decreto"))) Then TxtDecreto = Trim(TblLivDepartamentoAux("Decreto")) Else TxtDecreto = ""
    If Not (IsNull(TblLivDepartamentoAux("IpiCF"))) Then TxtIpiCF = Trim(TblLivDepartamentoAux("IpiCF")) Else TxtIpiCF = ""
    If Not (IsNull(TblLivDepartamentoAux("IcmsSituacao"))) Then TxtIcmsSituacao = Trim(TblLivDepartamentoAux("IcmsSituacao")) Else TxtIcmsSituacao = ""
    If Not (IsNull(TblLivDepartamentoAux("IpiSituacao"))) Then TxtIpiSituacao = Trim(TblLivDepartamentoAux("IpiSituacao")) Else TxtIpiSituacao = ""
    If Not (IsNull(TblLivDepartamentoAux("TipoMovimento"))) Then TxtTipoMovimento = Trim(TblLivDepartamentoAux("TipoMovimento")) Else TxtTipoMovimento = ""
    DescricaoCfop
    DescricaoTipoMovimento
    Chave = TxtChave
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    If TxtDecreto = "" Then TxtDecreto = " "
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Chave": CpoTxt(NCpo) = TxtChave: CpoMas(NCpo) = "A12"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Departamento": CpoTxt(NCpo) = TxtDepartamento: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Uf": CpoTxt(NCpo) = TxtUf: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cfop": CpoTxt(NCpo) = TxtCfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Descricao": CpoTxt(NCpo) = TxtDescricao: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IcmsBase": CpoTxt(NCpo) = TxtIcmsBase: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IcmsAliquota": CpoTxt(NCpo) = TxtIcmsAliquota: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IcmsIsenta": CpoTxt(NCpo) = TxtIcmsIsenta: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IcmsOutras": CpoTxt(NCpo) = TxtIcmsOutras: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IpiBase": CpoTxt(NCpo) = TxtIpiBase: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IpiAliquota": CpoTxt(NCpo) = TxtIpiAliquota: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IpiIsenta": CpoTxt(NCpo) = TxtIpiIsenta: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IpiOutras": CpoTxt(NCpo) = TxtIpiOutras: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Decreto": CpoTxt(NCpo) = TxtDecreto: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IpiCF": CpoTxt(NCpo) = TxtIpiCF: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IcmsSituacao": CpoTxt(NCpo) = TxtIcmsSituacao: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "IpiSituacao": CpoTxt(NCpo) = TxtIpiSituacao: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TxtTipoMovimento: CpoMas(NCpo) = "###"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE LivDepartamento WHERE Chave = " + MSqlStr(TxtChave)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        SQL = " SELECT Max(Chave) FROM LivDepartamento"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxChave = 0
        If Not (TblCons.EOF) Then MaxChave = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = " SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(TxtChave)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If MVal(TxtChave) < Val(MaxChave) Then TxtChave = MaxChave
            TxtChave = CStr(Val(TxtChave) + 1)
            MascTip = "A12": MascCpo = TxtChave: Mascara: TxtChave = MascRet
            CpoTxt(1) = TxtChave
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO LivDepartamento(" + Chr(13)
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
        '************************************************************************************************************************
        SQL = "UPDATE LivDepartamento SET " + Chr(13)
        SQL = SQL + " Descricao = " + MSqlStr(TxtDescricao)
        SQL = SQL + Chr(13) + "WHERE Departamento =" + MSqlStr(TxtDepartamento)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivDepartamento SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Chave=" + MSqlStr(Chave)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE LivDepartamento SET " + Chr(13)
        SQL = SQL + " Descricao = " + MSqlStr(TxtDescricao)
        SQL = SQL + Chr(13) + "WHERE Departamento =" + MSqlStr(TxtDepartamento)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtChave = ""
    TxtDepartamento = ""
    TxtUf = ""
    TxtCfop = ""
    TxtDescricao = ""
    TxtIcmsBase = ""
    TxtIcmsAliquota = ""
    TxtIcmsIsenta = ""
    TxtIcmsOutras = ""
    TxtIpiBase = ""
    TxtIpiAliquota = ""
    TxtIpiIsenta = ""
    TxtIpiOutras = ""
    TxtDecreto = ""
    TxtIpiCF = ""
    LblCfopDescricao.Caption = ""
    TxtIcmsSituacao = ""
    TxtIpiSituacao = ""
    TxtTipoMovimento = ""
    LblTipoMovimentoDescricao.Caption = ""
    FocoPoint = False
    TxtChave.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtChave = "" Then TxtChave.SetFocus: Exit Sub
    If TxtDepartamento = "" Then TxtDepartamento.SetFocus: Exit Sub
    If TxtUf = "" Then TxtUf.SetFocus: Exit Sub
    If TxtCfop = "" Then TxtCfop.SetFocus: Exit Sub
    If TxtDescricao = "" Then TxtDescricao.SetFocus: Exit Sub
    If TxtIcmsBase = "" Then TxtIcmsBase.SetFocus: Exit Sub
    If TxtIcmsAliquota = "" Then TxtIcmsAliquota.SetFocus: Exit Sub
    If TxtIcmsIsenta = "" Then TxtIcmsIsenta.SetFocus: Exit Sub
    If TxtIcmsOutras = "" Then TxtIcmsOutras.SetFocus: Exit Sub
    If TxtIpiBase = "" Then TxtIpiBase.SetFocus: Exit Sub
    If TxtIpiAliquota = "" Then TxtIpiAliquota.SetFocus: Exit Sub
    If TxtIpiIsenta = "" Then TxtIpiIsenta.SetFocus: Exit Sub
    If TxtIpiOutras = "" Then TxtIpiOutras.SetFocus: Exit Sub
    If TxtIcmsSituacao = "" Then TxtIcmsSituacao.SetFocus: Exit Sub
    If TxtIpiSituacao = "" Then TxtIpiSituacao.SetFocus: Exit Sub
    If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: Exit Sub
    'If TxtDecreto = "" Then TxtDecreto.SetFocus: Exit Sub
    'If TxtIpiCF = "" Then TxtIpiCF.SetFocus: Exit Sub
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
        TxtDepartamento.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtDepartamento.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtDepartamento.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtDepartamento.SetFocus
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
        OptChave.Visible = True
        OptCfop.Visible = True
        Navega.Visible = True
        OptChave.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivDepartamento.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivDepartamento"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivDepartamento.Show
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
        If Chave <> TxtChave Then
            SQL = " SELECT Chave FROM LivDepartamento WHERE Chave = " + MSqlStr(TxtChave)
            Set TblLivDepartamento = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivDepartamento.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtChave.SetFocus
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
    OptChave_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtChave = "" Then Exit Sub
    Botao_Gravar
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    If Opcao <> "I" Then
        Limpa_Campos
    End If
10
    Gravar.Enabled = False
    TxtDepartamento.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblLivDepartamento.MoveFirst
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
    If TblLivDepartamento.BOF Then Exit Sub
    TblLivDepartamento.MovePrevious
    If TblLivDepartamento.BOF Then Exit Sub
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
    If TblLivDepartamento.EOF Then Exit Sub
    TblLivDepartamento.MoveNext
    If TblLivDepartamento.EOF Then Exit Sub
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
    TblLivDepartamento.MoveLast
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
    Navega.SelStart = TblLivDepartamento.AbsolutePosition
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
    TblLivDepartamento.MoveFirst
    TblLivDepartamento.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptChave_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM LivDepartamento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Chave FROM LivDepartamento ORDER BY Chave"
    Set TblLivDepartamento = AbreTabela.SqlSELECT(SQL)
    TblLivDepartamento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptChave_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptCfop_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM LivDepartamento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Chave FROM LivDepartamento ORDER BY Cfop"
    Set TblLivDepartamento = AbreTabela.SqlSELECT(SQL)
    TblLivDepartamento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptCfop_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtChave_GotFocus()
    If TxtDepartamento <> "" And TxtUf <> "" And TxtCfop <> "" Then
        TxtChave = TxtDepartamento + "-" + TxtUf + "-" + TxtCfop
    End If
    MensStatusBar "[F1]-Grid"
    TxtChave.SelStart = 0
    TxtChave.SelLength = Len(TxtChave)
    TxtChave.BackColor = &H80000016
End Sub
Private Sub TxtChave_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtChave = ""
        FocoPoint = True
        Set Foco = Me.TxtChave
        FrmGridLivDepartamento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtChave_KeyPress(KeyAscii As Integer)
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
Private Sub TxtChave_LostFocus()
    TxtChave.BackColor = &H80000005
    If TxtChave = "" Then Exit Sub
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtChave = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    SQL = " SELECT Chave FROM LivDepartamento WHERE Chave = " + MSqlStr(TxtChave)
    Set TblLivDepartamento = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivDepartamento.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
            Limpa_Campos
            TxtChave.SetFocus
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
            Limpa_Campos
            TxtDepartamento.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtDepartamento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDepartamento.SelStart = 0
    TxtDepartamento.SelLength = Len(TxtDepartamento)
    TxtDepartamento.BackColor = &H80000016
End Sub
Private Sub TxtDepartamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDepartamento = "0000"
        FocoPoint = True
        Set Foco = Me.TxtDepartamento
        FrmGridLivDepartamento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDepartamento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDepartamento_LostFocus()
    MensStatusBar ""
    TxtDepartamento.BackColor = &H80000005
    If Len(TxtDepartamento) <> 0 Then
        MascTip = "####": MascCpo = TxtDepartamento: Mascara: TxtDepartamento = MascRet
        If TxtDepartamento = "0026" Then TxtDescricao = "FRETES ATRAVES DE CT"
    Else
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtUf_GotFocus()
    MensStatusBar ""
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUF_LostFocus()
    TxtUf.BackColor = &H80000005
    If TxtUf <> "" Then
        If TxtUf = "IM" Then Exit Sub
        If TxtUf = "EX" Then Exit Sub
        If TxtUf = "RS" Then Exit Sub
        If TxtUf = "SC" Then Exit Sub
        If TxtUf = "PR" Then Exit Sub
        If TxtUf = "SP" Then Exit Sub
        If TxtUf = "RJ" Then Exit Sub
        If TxtUf = "ES" Then Exit Sub
        If TxtUf = "MG" Then Exit Sub
        If TxtUf = "MS" Then Exit Sub
        If TxtUf = "GO" Then Exit Sub
        If TxtUf = "DF" Then Exit Sub
        If TxtUf = "TO" Then Exit Sub
        If TxtUf = "MT" Then Exit Sub
        If TxtUf = "MA" Then Exit Sub
        If TxtUf = "PI" Then Exit Sub
        If TxtUf = "BA" Then Exit Sub
        If TxtUf = "CE" Then Exit Sub
        If TxtUf = "RN" Then Exit Sub
        If TxtUf = "PB" Then Exit Sub
        If TxtUf = "PE" Then Exit Sub
        If TxtUf = "AL" Then Exit Sub
        If TxtUf = "SE" Then Exit Sub
        If TxtUf = "FN" Then Exit Sub
        If TxtUf = "PA" Then Exit Sub
        If TxtUf = "AP" Then Exit Sub
        If TxtUf = "RO" Then Exit Sub
        If TxtUf = "RR" Then Exit Sub
        If TxtUf = "AM" Then Exit Sub
        If TxtUf = "AC" Then Exit Sub
        TxtUf.SetFocus
    End If
End Sub
Private Sub TxtCfop_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCfop.SelStart = 0
    TxtCfop.SelLength = Len(TxtCfop)
    TxtCfop.BackColor = &H80000016
End Sub
Private Sub TxtCfop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfop = ""
        FocoPoint = True
        Set Foco = Me.TxtCfop
        FrmGridLivCFOP.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCfop_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCfop_LostFocus()
    TxtCfop.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCfop) <> 0 Then
        MascTip = "####": MascCpo = TxtCfop: Mascara: TxtCfop = MascRet
        DescricaoCfop
    End If
End Sub
Private Sub DescricaoCfop()
    On Error Resume Next
    SQL = " SELECT * FROM LivCfop WHERE CODIGO = " + MSqlStr(TxtCfop)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCfopDescricao.Caption = TblCons("Nome")
    Else
        LblCfopDescricao.Caption = ""
        If TxtCfop <> "" Then
            MsgBox "Cfop Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCfop.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDescricao_GotFocus()
    If TxtDepartamento = "0026" Then TxtDescricao = "FRETES ATRAVES DE CT"
    TxtDescricao.SelStart = 0
    TxtDescricao.SelLength = Len(TxtDescricao)
    TxtDescricao.BackColor = &H80000016
End Sub
Private Sub TxtDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescricao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
    If TxtDepartamento = "0026" Then TxtDescricao = "FRETES ATRAVES DE CT"
End Sub
Private Sub TxtIcmsBase_GotFocus()
    TxtIcmsBase.SelStart = 0
    TxtIcmsBase.SelLength = Len(TxtIcmsBase)
    TxtIcmsBase.BackColor = &H80000016
End Sub
Private Sub TxtIcmsBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsBase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsBase_LostFocus()
    TxtIcmsBase.BackColor = &H80000005
    If Len(TxtIcmsBase) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtIcmsBase: Mascara: TxtIcmsBase = MascRet
    End If
End Sub
Private Sub TxtIcmsAliquota_GotFocus()
    TxtIcmsAliquota.SelStart = 0
    TxtIcmsAliquota.SelLength = Len(TxtIcmsAliquota)
    TxtIcmsAliquota.BackColor = &H80000016
End Sub
Private Sub TxtIcmsAliquota_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsAliquota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsAliquota_LostFocus()
    TxtIcmsAliquota.BackColor = &H80000005
    If Len(TxtIcmsAliquota) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtIcmsAliquota: Mascara: TxtIcmsAliquota = MascRet
    End If
End Sub
Private Sub TxtIcmsIsenta_GotFocus()
    TxtIcmsIsenta.SelStart = 0
    TxtIcmsIsenta.SelLength = Len(TxtIcmsIsenta)
    TxtIcmsIsenta.BackColor = &H80000016
End Sub
Private Sub TxtIcmsIsenta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsIsenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsIsenta_LostFocus()
    TxtIcmsIsenta.BackColor = &H80000005
    If Len(TxtIcmsIsenta) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtIcmsIsenta: Mascara: TxtIcmsIsenta = MascRet
    End If
End Sub
Private Sub TxtIcmsOutras_GotFocus()
    TxtIcmsOutras.SelStart = 0
    TxtIcmsOutras.SelLength = Len(TxtIcmsOutras)
    TxtIcmsOutras.BackColor = &H80000016
End Sub
Private Sub TxtIcmsOutras_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsOutras_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsOutras_LostFocus()
    TxtIcmsOutras.BackColor = &H80000005
    If Len(TxtIcmsOutras) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtIcmsOutras: Mascara: TxtIcmsOutras = MascRet
    End If
End Sub
Private Sub TxtIpiBase_GotFocus()
    TxtIpiBase.SelStart = 0
    TxtIpiBase.SelLength = Len(TxtIpiBase)
    TxtIpiBase.BackColor = &H80000016
End Sub
Private Sub TxtIpiBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpiBase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpiBase_LostFocus()
    TxtIpiBase.BackColor = &H80000005
    If Len(TxtIpiBase) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtIpiBase: Mascara: TxtIpiBase = MascRet
    End If
End Sub
Private Sub TxtIpiAliquota_GotFocus()
    TxtIpiAliquota.SelStart = 0
    TxtIpiAliquota.SelLength = Len(TxtIpiAliquota)
    TxtIpiAliquota.BackColor = &H80000016
End Sub
Private Sub TxtIpiAliquota_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpiAliquota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpiAliquota_LostFocus()
    TxtIpiAliquota.BackColor = &H80000005
    If Len(TxtIpiAliquota) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtIpiAliquota: Mascara: TxtIpiAliquota = MascRet
    End If
End Sub
Private Sub TxtIpiIsenta_GotFocus()
    TxtIpiIsenta.SelStart = 0
    TxtIpiIsenta.SelLength = Len(TxtIpiIsenta)
    TxtIpiIsenta.BackColor = &H80000016
End Sub
Private Sub TxtIpiIsenta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpiIsenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpiIsenta_LostFocus()
    TxtIpiIsenta.BackColor = &H80000005
    If Len(TxtIpiIsenta) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtIpiIsenta: Mascara: TxtIpiIsenta = MascRet
    End If
End Sub
Private Sub TxtIpiOutras_GotFocus()
    TxtIpiOutras.SelStart = 0
    TxtIpiOutras.SelLength = Len(TxtIpiOutras)
    TxtIpiOutras.BackColor = &H80000016
End Sub
Private Sub TxtIpiOutras_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpiOutras_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpiOutras_LostFocus()
    TxtIpiOutras.BackColor = &H80000005
    If Len(TxtIpiOutras) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtIpiOutras: Mascara: TxtIpiOutras = MascRet
    End If
End Sub
Private Sub TxtDecreto_GotFocus()
    TxtDecreto.SelStart = 0
    TxtDecreto.SelLength = Len(TxtDecreto)
    TxtDecreto.BackColor = &H80000016
End Sub
Private Sub TxtDecreto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDecreto_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDecreto_LostFocus()
    TxtDecreto.BackColor = &H80000005
End Sub
Private Sub TxtIpiCF_GotFocus()
    TxtIpiCF.SelStart = 0
    TxtIpiCF.SelLength = Len(TxtIpiCF)
    TxtIpiCF.BackColor = &H80000016
End Sub
Private Sub TxtIpiCF_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpiCF_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub 'Botao_Gravar:
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpiCF_LostFocus()
    TxtIpiCF.BackColor = &H80000005
End Sub
Private Sub TxtIcmsSituacao_GotFocus()
    TxtIcmsSituacao.SelStart = 0
    TxtIcmsSituacao.SelLength = Len(TxtIcmsSituacao)
    TxtIcmsSituacao.BackColor = &H80000016
End Sub
Private Sub TxtIcmsSituacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsSituacao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIcmsSituacao_LostFocus()
    TxtIcmsSituacao.BackColor = &H80000005
    If TxtIcmsSituacao <> "" Then
        If Not (TxtIcmsSituacao = "ST" Or TxtIcmsSituacao = "TS" Or TxtIcmsSituacao = "TR" Or TxtIcmsSituacao = "IS" Or TxtIcmsSituacao = "OU" Or TxtIcmsSituacao = "RI" Or TxtIcmsSituacao = "RO" Or TxtIcmsSituacao = "DF") Then
            TxtIcmsSituacao.SetFocus
        End If
    End If
End Sub
Private Sub TxtIpiSituacao_GotFocus()
    TxtIpiSituacao.SelStart = 0
    TxtIpiSituacao.SelLength = Len(TxtIpiSituacao)
    TxtIpiSituacao.BackColor = &H80000016
End Sub
Private Sub TxtIpiSituacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpiSituacao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIpiSituacao_LostFocus()
    TxtIpiSituacao.BackColor = &H80000005
    If TxtIpiSituacao <> "" Then
        If Not (TxtIpiSituacao = "ST" Or TxtIpiSituacao = "TR" Or TxtIpiSituacao = "IS" Or TxtIpiSituacao = "OU") Then
            TxtIpiSituacao.SetFocus
        End If
    End If
End Sub
Private Sub TxtTipoMovimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTipoMovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DescricaoTipoMovimento
    End If
End Sub
Private Sub DescricaoTipoMovimento()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE CODIGO = " + MSqlStr(TxtTipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoMovimentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoMovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            MsgBox "TipoMovimento Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
