VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Caf"
   ClientHeight    =   6735
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   12345
   Icon            =   "MdiForm1.frx":0000
   LinkTopic       =   "MDIForm1"
   Picture         =   "MdiForm1.frx":030A
   ScrollBars      =   0   'False
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture2 
      Align           =   1  'Align Top
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   12285
      TabIndex        =   20
      Top             =   0
      Width           =   12345
      Begin VB.Image Image4 
         Height          =   480
         Left            =   0
         Picture         =   "MdiForm1.frx":1F5D
         Top             =   0
         Visible         =   0   'False
         Width           =   480
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   12285
      TabIndex        =   10
      Top             =   615
      Visible         =   0   'False
      Width           =   12345
      Begin Threed.SSCommand CmdSair 
         Height          =   525
         Left            =   11280
         TabIndex        =   8
         ToolTipText     =   "Abandonar o Sistema"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":2267
      End
      Begin Threed.SSCommand CmdWorkEmp 
         Height          =   525
         Left            =   7740
         TabIndex        =   0
         ToolTipText     =   "Data e Empresa de Serviço"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":2581
      End
      Begin Threed.SSCommand CmdCafClasse 
         Height          =   525
         Left            =   1110
         TabIndex        =   3
         ToolTipText     =   "Cadastro de Classes"
         Top             =   0
         Visible         =   0   'False
         Width           =   495
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":289B
      End
      Begin Threed.SSCommand CmdCafBens 
         Height          =   525
         Left            =   0
         TabIndex        =   1
         ToolTipText     =   "Cadastro de Bens-Ativo Fixo Contabil"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":2BB5
      End
      Begin Threed.SSCommand CmdCadCCusto 
         Height          =   525
         Left            =   5370
         TabIndex        =   2
         ToolTipText     =   "Cadastro de Centros de Custo"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":2ECF
      End
      Begin Threed.SSCommand CmdCadEmpresa 
         Height          =   525
         Left            =   1620
         TabIndex        =   4
         ToolTipText     =   "Cadastro de Empresas"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":31E9
      End
      Begin Threed.SSCommand CmdCadFornecedor 
         Height          =   525
         Left            =   2160
         TabIndex        =   5
         ToolTipText     =   "Cadastro de Fornecedores"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":3503
      End
      Begin Threed.SSCommand CmdCafLocal 
         Height          =   525
         Left            =   2700
         TabIndex        =   6
         ToolTipText     =   "Cadastro de Locais"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":381D
      End
      Begin Threed.SSCommand CmdCafUfir 
         Height          =   525
         Left            =   3240
         TabIndex        =   7
         ToolTipText     =   "Cadastro de Ufirs-Ativo Fixo Contabil"""
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":3B37
      End
      Begin Threed.SSCommand CmdCafGrupo 
         Height          =   525
         Left            =   5880
         TabIndex        =   12
         ToolTipText     =   "Cadastro de Grupos"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":3E51
      End
      Begin Threed.SSCommand CmdCafCalculo 
         Height          =   525
         Left            =   4320
         TabIndex        =   13
         ToolTipText     =   "Calculo Mensal-Ativo Fixo Contabil"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":472B
      End
      Begin Threed.SSCommand CmdCafBens51 
         Height          =   525
         Left            =   540
         TabIndex        =   15
         ToolTipText     =   "Cadastro de Bens-Patrimônio"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":4A45
      End
      Begin Threed.SSCommand CmdCafCalculo51 
         Height          =   525
         Left            =   4860
         TabIndex        =   16
         ToolTipText     =   "Calculo Mensal-Patrimônio"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":531F
      End
      Begin Threed.SSCommand CmdCafUfir51 
         Height          =   525
         Left            =   3780
         TabIndex        =   17
         ToolTipText     =   "Cadastro de UFIRS e Fatores-Patrimônio"
         Top             =   0
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":5639
      End
      Begin Threed.SSCommand CmdMenu 
         Height          =   525
         Left            =   7050
         TabIndex        =   18
         ToolTipText     =   "Sistema Integrado-Menu"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":5953
      End
      Begin VB.Label LblVer 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   10545
         TabIndex        =   19
         Top             =   150
         Width           =   75
      End
      Begin VB.Label LblFpgPeriodo 
         Caption         =   "LblFpgPeriodo"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   9990
         TabIndex        =   14
         Top             =   390
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   9840
         TabIndex        =   11
         Top             =   90
         Width           =   1335
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8430
         Picture         =   "MdiForm1.frx":622D
         Top             =   0
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image Image2 
         Height          =   480
         Left            =   0
         Picture         =   "MdiForm1.frx":6537
         Top             =   0
         Visible         =   0   'False
         Width           =   480
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6360
      Width           =   12345
      _ExtentX        =   21775
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   7445
            MinWidth        =   6175
            Picture         =   "MdiForm1.frx":6841
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   794
            MinWidth        =   794
            Object.ToolTipText     =   "Formulário Aberto"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5644
            MinWidth        =   5644
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   4410
            MinWidth        =   4410
            Text            =   "Linner Informática Ltda."
            TextSave        =   "Linner Informática Ltda."
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "04/01/2024"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "11:21"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Crystal.CrystalReport Imprimir 
      Left            =   0
      Top             =   600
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
   Begin VB.Menu MnuArq 
      Caption         =   "&Arquivo"
      Begin VB.Menu MnuSair 
         Caption         =   "&Sair"
      End
   End
   Begin VB.Menu MnuCad 
      Caption         =   "&Cadastros"
      Begin VB.Menu MnuCafBens 
         Caption         =   "&Bens-Ativo Fixo Contabil"
      End
      Begin VB.Menu MnuCafBens51 
         Caption         =   "&Bens-Patrimônio"
      End
      Begin VB.Menu MnuCadCCusto 
         Caption         =   "&Centros de Custo"
      End
      Begin VB.Menu MnuCafClasse 
         Caption         =   "&Classes"
      End
      Begin VB.Menu MnuCafCont 
         Caption         =   "&Contas Contábeis"
      End
      Begin VB.Menu MnuCadEmp 
         Caption         =   "&Empresas"
         Begin VB.Menu MnuCadEmpresa 
            Caption         =   "Cadastro"
         End
         Begin VB.Menu MnuCafCadEmpresa 
            Caption         =   "Dados Complemetares"
         End
      End
      Begin VB.Menu MnuCadFornecedor 
         Caption         =   "&Fornecedores"
      End
      Begin VB.Menu MnuCafGrupo 
         Caption         =   "&Grupos"
      End
      Begin VB.Menu MnuCafLocal 
         Caption         =   "&Locais"
      End
      Begin VB.Menu MnuCadTipoMovimento 
         Caption         =   "&Tipos de Movimentos"
      End
      Begin VB.Menu MnuCafUfir 
         Caption         =   "&Ufirs-Ativo Fixo Contabil"
      End
      Begin VB.Menu MnuCafUfir51 
         Caption         =   "&Ufirs e Fatores-Patrimônio"
      End
   End
   Begin VB.Menu MnuOperacional 
      Caption         =   "&Operacionais"
      Begin VB.Menu MnuCafCalculo 
         Caption         =   "&Calculo Mensal-Ativo Fixo Contabil"
      End
      Begin VB.Menu MnuCafCalculo51 
         Caption         =   "&Calculo Mensal-Patrimônio"
      End
      Begin VB.Menu lkk 
         Caption         =   "-"
      End
      Begin VB.Menu MnuCafCalculoCancelar 
         Caption         =   "&Cancelamento dos Calculos-Ativo Fixo Contabil"
      End
      Begin VB.Menu MnuCafCalculoCancelar51 
         Caption         =   "&Cancelamento dos Calculos-Patrimônio"
      End
   End
   Begin VB.Menu MnuRelatorio 
      Caption         =   "&Relatórios"
      Begin VB.Menu MnuCafRelsBens 
         Caption         =   "&Cadastro de Bens-Ativo Fixo Contabil"
      End
      Begin VB.Menu MnuCafRelsBens51 
         Caption         =   "&Cadastro de Bens-Patrimônio"
      End
      Begin VB.Menu MnuFilcal 
         Caption         =   "&Fiscais"
         Begin VB.Menu Mnu1 
            Caption         =   "&Antes do Cálculo"
            Begin VB.Menu MnuCafRelAquisicao 
               Caption         =   "&Aquisição de Bens"
            End
            Begin VB.Menu MnuCafRelBaixa 
               Caption         =   "&Baixas de Bens"
            End
         End
         Begin VB.Menu Mnuja 
            Caption         =   "&Após o Cálculo"
            Begin VB.Menu MnuCafRelMapa 
               Caption         =   "&Mapa Correção Monetária-Mod.3"
            End
            Begin VB.Menu MnuCafRelCMonetaria 
               Caption         =   "&Movimentos e Resumos de Correções e Depreciações"
            End
            Begin VB.Menu MnuCafRelRazao 
               Caption         =   "&Razões Auxiliares"
            End
         End
      End
   End
   Begin VB.Menu MnuMenu 
      Caption         =   "&Menu"
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Ativar As String
Dim MsgCorreio As Integer
Private Sub MDIForm_Load()
    '****************************************************************************************************************************
    Picture1.Visible = False
    '****************************************************************************************************************************
    AtivarMdi
    '****************************************************************************************************************************
    VerificaAcesso
    Ativar = "Sair"
    Sair = False
    '****************************************************************************************************************************
    MDIForm1.Caption = "Caf" + Mid(MLeft(Me.Caption, "["), 4)
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    Picture1.Visible = True
    Picture2.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Sub Picture1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = MDIForm1.Caption
    StatusBar1.Panels(1).Picture = Image1.Picture
    StatusBar1.Panels(2).Picture = Image2.Picture
End Sub
Private Sub MDIForm_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = MDIForm1.Caption
    StatusBar1.Panels(1).Picture = Image1.Picture
    StatusBar1.Panels(2).Picture = Image2.Picture
End Sub
Private Sub MDIForm_Resize()
    '****************************************************************************************************************************
    CmdSair.Left = MDIForm1.Width - 700
    LblData.Left = CmdSair.Left - LblData.Width - 200: DoEvents
    CmdMenu.Left = CmdWorkEmp.Left - CmdMenu.Width - 500
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Ativar = "Sair" Then
        MsgSair = MsgBox("Deseja realmente abandonar a aplicação ?", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
        If MsgSair = vbYes Then
            Cancel = False
        Else
            Cancel = True
        End If
    End If
End Sub
'********************************************************************************************************************************
'************************************************* CHAMADAS DE PROGRAMAS ********************************************************
'************************************************* PADRAO ***********************************************************************
'********************************************************************************************************************************
Private Sub CmdWorkEmp_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Data e Empresa de Serviço"
    StatusBar1.Panels(1).Picture = CmdWorkEmp.Picture
End Sub
Private Sub CmdWorkEmp_Click()
    FrmMnuWorkEmp.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuSobre_Click()
    FrmSobre.Show
End Sub
Private Sub CmdSobre_Click()
    FrmSobre.Show
End Sub
Private Sub CmdSobre_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Informações Sobre o Sistema"
    StatusBar1.Panels(1).Picture = CmdSobre.Picture
End Sub
Private Sub MnuSair_Click()
    Ativar = "Sair"
    Unload Me
End Sub
Private Sub CmdSair_Click()
    Ativar = "Sair"
    Unload Me
End Sub
Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Abandonar o Sistema"
    StatusBar1.Panels(1).Picture = CmdSair.Picture
End Sub
'********************************************************************************************************************************
Private Sub MnuMenu_Click()
    CmdMenu_Click
End Sub
Private Sub CmdMenu_Click()
    If ArquivExiste(PastaLinnerExe + "Menu.Exe") Then Ativar = "" + PastaLinnerExe + "Menu.Exe": Unload Me
    If ArquivExiste(PastaLinnerExe + "Linner_Com.Exe") Then Ativar = "" + PastaLinnerExe + "Linner_Com.Exe": Unload Me
    If ArquivExiste(PastaLinnerExe + "Linner.Exe") Then Ativar = "" + PastaLinnerExe + "Linner.Exe": Unload Me
End Sub
Private Sub CmdMenu_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Sistema Integrado - Menu"
   StatusBar1.Panels(1).Picture = CmdMenu.Picture
End Sub
'********************************************************************************************************************************
'************************************************* CHAMADAS DE PROGRAMAS ********************************************************
'********************************************************************************************************************************
Private Sub CmdCafBens_Click()
    On Error Resume Next
    FrmCafBens.Show
End Sub
Private Sub CmdCafBens_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de Bens-Ativo Fixo Contabil"
    StatusBar1.Panels(1).Picture = CmdCafBens.Picture
End Sub
Private Sub MnuCafBens_Click()
    On Error Resume Next
    FrmCafBens.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdCadCCusto_Click()
    FrmCadCCusto.Show
End Sub
Private Sub CmdCadCCusto_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de Centros de Custo"
    StatusBar1.Panels(1).Picture = CmdCadCCusto.Picture
End Sub
Private Sub MnuCadCCusto_Click()
    FrmCadCCusto.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdCafClasse_Click()
    FrmCafClasse.Show
End Sub
Private Sub CmdCafClasse_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de Classes"
    StatusBar1.Panels(1).Picture = CmdCafClasse.Picture
End Sub
Private Sub MnuCafClasse_Click()
    FrmCafClasse.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCafCont_Click()
    FrmCafCont.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdCadEmpresa_Click()
    FrmCadEmpresa.Show
End Sub
Private Sub CmdCadEmpresa_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de Empresas"
    StatusBar1.Panels(1).Picture = CmdCadEmpresa.Picture
End Sub
Private Sub MnuCadEmpresa_Click()
    FrmCadEmpresa.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCafCadEmpresa_Click()
    FrmCafCadEmpresa.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdCadFornecedor_Click()
    FrmCadFornecedor.Show
End Sub
Private Sub CmdCadFornecedor_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de Fornecedores"
    StatusBar1.Panels(1).Picture = CmdCadFornecedor.Picture
End Sub
Private Sub MnuCadFornecedor_Click()
    FrmCadFornecedor.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdCafGrupo_Click()
    FrmCafGrupo.Show
End Sub
Private Sub CmdCafGrupo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de Grupos"
    StatusBar1.Panels(1).Picture = CmdCafGrupo.Picture
End Sub
Private Sub MnuCafGrupo_Click()
    FrmCafGrupo.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdCafLocal_Click()
    FrmCafLocal.Show
End Sub
Private Sub CmdCafLocal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de Locais"
    StatusBar1.Panels(1).Picture = CmdCafLocal.Picture
End Sub
Private Sub MnuCafLocal_Click()
    FrmCafLocal.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCadTipoMovimento_Click()
    FrmCadTipoMovimento.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdCafUfir_Click()
    FrmCafUfir.Show
End Sub
Private Sub CmdCafUfir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Cadastro de UFIRS-Ativo Fixo Contabil"
    StatusBar1.Panels(1).Picture = CmdCafUfir.Picture
End Sub
Private Sub MnuCafUfir_Click()
    FrmCafUfir.Show
End Sub
'********************************************************************************************************************************
Private Sub CmdCafCalculo_Click()
    On Error Resume Next
    FrmCafCalculo.Show
End Sub
Private Sub CmdCafCalculo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Calculo Mensal-Ativo Fixo Contabil"
    StatusBar1.Panels(1).Picture = CmdCafCalculo.Picture
End Sub
Private Sub MnuCafCalculo_Click()
    On Error Resume Next
    FrmCafCalculo.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCafCalculoCancelar_Click()
    FrmCafCalculoCancelar.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCafRelsBens_Click()
    FrmCafRelsBens.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCafRelAquisicao_Click()
    FrmCafRelAquisicao.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCafRelBaixa_Click()
    FrmCafRelBaixa.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCafRelCMonetaria_Click()
    FrmCafRelCMonetaria.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCafRelRazao_Click()
    FrmCafRelRazao.Show
End Sub
'********************************************************************************************************************************
Private Sub MnuCafRelMapa_Click()
    FrmCafRelMapa.Show
End Sub
'*********************************************************************************************************************************
Private Sub VerificaAcesso()
    Dim Frm(100)                                                               As String
    Dim FrmNome(100)                                                           As String
    '****************************************************************************************************************************
    If TabelaExiste("VI_SL_SUPERUS") = True Then
        CmdPos = 0
        CmdCafUfir51.Visible = False
        CmdCafCalculo51.Visible = False
        CmdCafBens51.Visible = False
        MnuCafBens51.Visible = False
        MnuCafUfir51.Visible = False
        MnuCafCalculo51.Visible = False
        MnuCafCalculoCancelar51.Visible = False
        MnuCafRelsBens51.Visible = False
        MnuCafBens.Enabled = True: CmdCafBens.Visible = True: CmdCafBens.Left = CmdPos: CmdPos = CmdPos + 500
        MnuCadCCusto.Enabled = True: CmdCadCCusto.Visible = True: CmdCadCCusto.Left = CmdPos: CmdPos = CmdPos + 500
        MnuCafClasse.Enabled = True: CmdCafClasse.Visible = True: MnuCafCont.Enabled = True: CmdCafClasse.Left = CmdPos: CmdPos = CmdPos + 500
        MnuCadEmpresa.Enabled = True: CmdCadEmpresa.Visible = True: MnuCafCadEmpresa.Enabled = True: CmdCadEmpresa.Left = CmdPos: CmdPos = CmdPos + 500
        MnuCadFornecedor.Enabled = True: CmdCadFornecedor.Visible = True: CmdCadFornecedor.Left = CmdPos: CmdPos = CmdPos + 500
        MnuCafGrupo.Enabled = True: CmdCafGrupo.Visible = True: CmdCafGrupo.Left = CmdPos: CmdPos = CmdPos + 500
        MnuCafLocal.Enabled = True: CmdCafLocal.Visible = True: CmdCafLocal.Left = CmdPos: CmdPos = CmdPos + 500
        MnuCadTipoMovimento.Enabled = True
        MnuCafUfir.Enabled = True: CmdCafUfir.Visible = True: CmdCafUfir.Left = CmdPos: CmdPos = CmdPos + 500
        MnuCafCalculo.Enabled = True: CmdCafCalculo.Visible = True: CmdCafCalculo.Left = CmdPos: CmdPos = CmdPos + 500
        MnuCafCalculoCancelar.Enabled = True
        MnuCafRelAquisicao.Enabled = True
        MnuCafRelBaixa.Enabled = True
        MnuCafRelsBens.Enabled = True
        MnuCafRelCMonetaria.Enabled = True
        MnuCafRelRazao.Enabled = True
        MnuCafRelMapa.Enabled = True
        Exit Sub
    End If
    '********************************************* PROGRAMAS ********************************************************************
    A = 0
    A = A + 1: Frm(A) = "CafBens":                         FrmNome(A) = "Cadastro de Bens-Ativo Fixo Contabil"
    A = A + 1: Frm(A) = "CadCCusto":                       FrmNome(A) = "Cadastro de Centros de Custos"
    A = A + 1: Frm(A) = "CafClasse":                       FrmNome(A) = "Cadastro de Classes de Patrimônio e Ativo Fixo"
    A = A + 1: Frm(A) = "CadEmpresa":                      FrmNome(A) = "Cadastro de Empresas"
    A = A + 1: Frm(A) = "CadFornecedor":                   FrmNome(A) = "Cadastro de Fornecedores"
    A = A + 1: Frm(A) = "CafGrupo":                        FrmNome(A) = "Cadastro de Clientes de Patrimônio e Ativo Fixo"
    A = A + 1: Frm(A) = "CafLocal":                        FrmNome(A) = "Cadastro de Locais de Patrimônio e Ativo Fixo"
    A = A + 1: Frm(A) = "CafUfir":                         FrmNome(A) = "Cadastro de Ufir-Ativo Fixo Contabil"
    A = A + 1: Frm(A) = "CafCalculo":                      FrmNome(A) = "Calculo Mensal-Ativo Fixo Contabil"
    A = A + 1: Frm(A) = "CafCalculoCancelar":              FrmNome(A) = "Calcelamento dos Calculos-Ativo Fixo Contabil"
    A = A + 1: Frm(A) = "CafRelAquisicao":                 FrmNome(A) = "Relatorio de Aquisições de Bens"
    A = A + 1: Frm(A) = "CafRelBaixa":                     FrmNome(A) = "Relatorio do Baixas de Bens"
    A = A + 1: Frm(A) = "CafRelsBens":                     FrmNome(A) = "Relatorio do Cadastro de Bens-Ativo Fixo Contabil"
    A = A + 1: Frm(A) = "CafRelCMonetaria":                FrmNome(A) = "Relatorio da Correção Monetario"
    A = A + 1: Frm(A) = "CafRelRazao":                     FrmNome(A) = "Razão Auxiliares"
    A = A + 1: Frm(A) = "CafRelMapa":                      FrmNome(A) = "Mapa da Correção Monetaria"
    A = A + 1: Frm(A) = "CadTipoMovimento":                FrmNome(A) = "Cadastro de Tipos de Movimentos"
    Formulario = A
    '********************************************* DESATIVA *********************************************************************
    MnuCafCalculoCancelar51.Visible = False
    MnuCafRelsBens51.Visible = False
    MnuCafBens.Enabled = False: CmdCafBens.Visible = False
    MnuCadCCusto.Enabled = False: CmdCadCCusto.Visible = False
    MnuCafClasse.Enabled = False: CmdCafClasse.Visible = False: MnuCafCont.Visible = False
    MnuCadEmpresa.Enabled = False: CmdCadEmpresa.Visible = False: MnuCafCadEmpresa.Enabled = False
    MnuCadFornecedor.Enabled = False: CmdCadFornecedor.Visible = False
    MnuCafGrupo.Enabled = False: CmdCafGrupo.Visible = False
    MnuCafLocal.Enabled = False: CmdCafLocal.Visible = False
    MnuCadTipoMovimento.Enabled = False
    MnuCafUfir.Enabled = False: CmdCafUfir.Visible = False
    MnuCafCalculo.Enabled = False: CmdCafCalculo.Visible = False
    MnuCafCalculoCancelar.Enabled = False
    MnuCafRelAquisicao.Enabled = False
    MnuCafRelBaixa.Enabled = False
    MnuCafRelsBens.Enabled = False
    MnuCafRelCMonetaria.Enabled = False
    MnuCafRelRazao.Enabled = False
    MnuCafRelMapa.Enabled = False
    CmdPos = 0
    GoTo 10
Ativa:
    '********************************************* A T I V A ********************************************************************
    If Programa = UCase("CafBens") Then MnuCafBens.Enabled = True: CmdCafBens.Visible = True: CmdCafBens.Left = CmdPos: CmdPos = CmdPos + 500
    If Programa = UCase("CadCCusto") Then MnuCadCCusto.Enabled = True: CmdCadCCusto.Visible = True: CmdCadCCusto.Left = CmdPos: CmdPos = CmdPos + 500
    If Programa = UCase("CafClasse") Then MnuCafClasse.Enabled = True: CmdCafClasse.Visible = True: MnuCafCont.Enabled = True: CmdCafClasse.Left = CmdPos: CmdPos = CmdPos + 500
    If Programa = UCase("CadEmpresa") Then MnuCadEmpresa.Enabled = True: CmdCadEmpresa.Visible = True: MnuCafCadEmpresa.Enabled = True: CmdCadEmpresa.Left = CmdPos: CmdPos = CmdPos + 500
    If Programa = UCase("CadFornecedor") Then MnuCadFornecedor.Enabled = True: CmdCadFornecedor.Visible = True: CmdCadFornecedor.Left = CmdPos: CmdPos = CmdPos + 500
    If Programa = UCase("CafGrupo") Then MnuCafGrupo.Enabled = True: CmdCafGrupo.Visible = True: CmdCafGrupo.Left = CmdPos: CmdPos = CmdPos + 500
    If Programa = UCase("CafLocal") Then MnuCafLocal.Enabled = True: CmdCafLocal.Visible = True: CmdCafLocal.Left = CmdPos: CmdPos = CmdPos + 500
    If Programa = UCase("CadTipoMovimento") Then MnuCadTipoMovimento.Enabled = True
    If Programa = UCase("CafUfir") Then MnuCafUfir.Enabled = True: CmdCafUfir.Visible = True: CmdCafUfir.Left = CmdPos: CmdPos = CmdPos + 500
    If Programa = UCase("CafCalculo") Then MnuCafCalculo.Enabled = True: CmdCafCalculo.Visible = True: CmdCafCalculo.Left = CmdPos: CmdPos = CmdPos + 500
    If Programa = UCase("CafCalculoCancelar") Then MnuCafCalculoCancelar.Enabled = True
    If Programa = UCase("CafRelAquisicao") Then MnuCafRelAquisicao.Enabled = True
    If Programa = UCase("CafRelBaixa") Then MnuCafRelBaixa.Enabled = True
    If Programa = UCase("CafRelsBens") Then MnuCafRelsBens.Enabled = True
    If Programa = UCase("CafRelCMonetaria") Then MnuCafRelCMonetaria.Enabled = True
    If Programa = UCase("CafRelRazao") Then MnuCafRelRazao.Enabled = True
    If Programa = UCase("CafRelMapa") Then MnuCafRelMapa.Enabled = True
    Return
10
    '********************************************* CADASTRAR PROGRAMA ***********************************************************
    For A = 1 To Formulario
        Programa = UCase(Frm(A))
        ProgramaNome = UCase(FrmNome(A))
        SQL = "SELECT Codigo FROM MnuPrograma WHERE Codigo = " + MSqlStr(Programa)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            SQL = "INSERT INTO MnuPrograma(Codigo, Nome)"
            SQL = SQL + " VALUES( "
            SQL = SQL + MSqlStr(Programa) + ", "
            SQL = SQL + AspTip + ProgramaNome + AspTip + ") "
            AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
        '***************************************** AJUSTAR DESCRIÇÃO ************************************************************
        If Len(Trim(ProgramaNome)) <> 0 Then
            SQL = "UPDATE MnuPrograma SET "
            SQL = SQL + " Nome = " + AspTip + ProgramaNome + AspTip
            SQL = SQL + " WHERE  "
            SQL = SQL + " Codigo = " + MSqlStr(Programa)
            SQL = SQL + " AND  "
            SQL = SQL + " DECODE(Nome,NULL,' ',Nome) <> " + AspTip + ProgramaNome + AspTip
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    '****************************************************************************************************************************
    '********************************************* ACESSAR **********************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuVinculo " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    SQL = SQL + "AND " + Chr(13)
    SQL = SQL + "Programa IN ("
    For A = 1 To Formulario
        Programa = UCase(Frm(A))
        SQL = SQL + MSqlStr(Programa)
        If A <> Formulario Then
            SQL = SQL + "," + Chr(13)
        Else
            SQL = SQL + ")" + Chr(13)
        End If
    Next A
    SQL = SQL + " ORDER BY Programa"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then GoTo 200
    TblCons.MoveFirst
100
    Programa = TblCons("Programa")
    Acesso = TblCons("Botao")
    If Acesso = "X" Then GoSub Ativa
    If TblCons.EOF Then GoTo 200
    TblCons.MoveNext
    If TblCons.EOF Then GoTo 200
    GoTo 100
200
    Set TblCons = Nothing
    Exit Sub
End Sub
'*********************************************************************************************************************************
Private Sub MDIForm_Unload(Cancel As Integer)
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = " SELECT TABLEName " + Chr(13)
        SQL = SQL + " FROM   Pg_CataLog.Pg_TABLES" + Chr(13)
        SQL = SQL + " WHERE UPPER (TABLEName) LIKE " + MSqlStr("T" + UsuarioCodigo + "%") + Chr(13)
        SQL = SQL + " AND   TABLEName NOT LIKE '%WORKEMP%'" + Chr(13)
        SQL = SQL + " ORDER BY TABLEName" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '*****************************************************************************************************************
                Me.Caption = "Eliminando Tabela " + TblCons("TABLEName")
                '*****************************************************************************************************************
                SQL = " DROP TABLE " + TblCons("TABLEName")
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    If UsuarioBanco = "ORACLE" Then
        '*************************************************************************************************************************
        SQL = " SELECT USER||'.'||TABLE_NAME AS Tabela" + Chr(13)
        SQL = SQL + " FROM USER_TABLES" + Chr(13)
        SQL = SQL + " WHERE  TABLE_NAME LIKE " + MSqlStr("T" + UsuarioCodigo + "%") + Chr(13)
        SQL = SQL + " AND    TABLE_NAME NOT LIKE '%WORKEMP%'" + Chr(13)
        SQL = SQL + " ORDER BY USER||'.'||TABLE_NAME" + Chr(13)
        Set TblPSqlTab = AbreTabela.SqlSELECT(SQL)
        If Not (TblPSqlTab.EOF) Then
            TblPSqlTab.MoveFirst
            While Not (TblPSqlTab.EOF)
                Tabela = TblPSqlTab("Tabela")
                '*****************************************************************************************************************
                Me.Caption = "Eliminando Tabela " + TblPSqlTab("Tabela")
                '*****************************************************************************************************************
                PSql = "DROP TABLE " + Tabela
                AbreTabela.SqlSELECT (PSql)
                '*****************************************************************************************************************
                TblPSqlTab.MoveNext
            Wend
        End If
        Set TblPSqlTab = Nothing
    End If
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    ServerOk = ""
    '*****************************************************************************************************************************
    FecharLiberacao (Ativar)
    End
End Sub
'********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
End Sub
