VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Sped"
   ClientHeight    =   6735
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   12345
   Icon            =   "MdiForm1.frx":0000
   LinkTopic       =   "MDIForm1"
   ScrollBars      =   0   'False
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   12285
      TabIndex        =   5
      Top             =   0
      Width           =   12345
      Begin Threed.SSCommand CmdLivSintegra 
         Height          =   525
         Left            =   2250
         TabIndex        =   13
         ToolTipText     =   "Seleciona Geração do SINTEGRA"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":08CA
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   525
         Left            =   11280
         TabIndex        =   3
         ToolTipText     =   "Abandonar o Sistema"
         Top             =   30
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":11A4
      End
      Begin Threed.SSCommand CmdSobre 
         Height          =   525
         Left            =   9210
         TabIndex        =   2
         ToolTipText     =   "Informações Sobre o Sistema"
         Top             =   30
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "MdiForm1.frx":14BE
      End
      Begin Threed.SSCommand CmdWorkEmp 
         Height          =   525
         Left            =   7740
         TabIndex        =   0
         ToolTipText     =   "Data e Empresa de Serviço"
         Top             =   30
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":17D8
      End
      Begin Threed.SSCommand CmdMenu 
         Height          =   525
         Left            =   6480
         TabIndex        =   1
         ToolTipText     =   "Sistema Integrado-Menu"
         Top             =   30
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":1AF2
      End
      Begin Threed.SSCommand CmdLivRelApuracao 
         Height          =   525
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Registro de Apuracao"
         Top             =   30
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":23CC
      End
      Begin Threed.SSCommand CmdLivPisCofins 
         Height          =   525
         Left            =   450
         TabIndex        =   9
         ToolTipText     =   "Seleciona Cadastro de Crédito e Débito de Pis e Cofins"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":26E6
      End
      Begin Threed.SSCommand CmdLivSped 
         Height          =   525
         Left            =   900
         TabIndex        =   10
         ToolTipText     =   "Sped Fiscal"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":2FC0
      End
      Begin Threed.SSCommand CmdLivOperRxSuperus 
         Height          =   525
         Left            =   1350
         TabIndex        =   11
         ToolTipText     =   "Integração Superus"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":389A
      End
      Begin Threed.SSCommand CmdLivSpedPisCofins 
         Height          =   525
         Left            =   1800
         TabIndex        =   12
         ToolTipText     =   "Sped Pis Cofins"
         Top             =   0
         Width           =   450
         _Version        =   65536
         _ExtentX        =   794
         _ExtentY        =   926
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":4174
      End
      Begin VB.Label LblFpgPeriodo 
         AutoSize        =   -1  'True
         Caption         =   "LblFpgPeriodo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   9960
         TabIndex        =   8
         Top             =   420
         Visible         =   0   'False
         Width           =   1020
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         Caption         =   "01/01/01"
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
         TabIndex        =   6
         Top             =   90
         Width           =   1335
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8430
         Picture         =   "MdiForm1.frx":4A4E
         Top             =   30
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image Image2 
         Height          =   480
         Left            =   0
         Picture         =   "MdiForm1.frx":4D58
         Top             =   0
         Visible         =   0   'False
         Width           =   480
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   4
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
            Picture         =   "MdiForm1.frx":5062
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
            TextSave        =   "18/06/2013"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "17:15"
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
      Begin VB.Menu MnuLivApuracao 
         Caption         =   "&Apuração de Icms"
      End
      Begin VB.Menu MnuLivCodApuracao 
         Caption         =   "&Códigos de Apurações Físcais/Sped"
      End
      Begin VB.Menu MnuLivCFOP 
         Caption         =   "&CFOP-Codigos Físcais"
      End
      Begin VB.Menu MnuLivECF 
         Caption         =   "&ECF-Emissor de Cupom Fiscal"
      End
      Begin VB.Menu MnuLivCadEmpresa 
         Caption         =   "&Empresa"
      End
      Begin VB.Menu MnuLivEstInv 
         Caption         =   "&Movimentações do Inventário Fiscal"
      End
      Begin VB.Menu MnuLivEstMov 
         Caption         =   "&Movimentações do Estoques Fiscais"
      End
      Begin VB.Menu MnuCadMunicipio 
         Caption         =   "&Municípios"
      End
      Begin VB.Menu MnuLivParametro 
         Caption         =   "&Parametros"
      End
      Begin VB.Menu MnuLivPC 
         Caption         =   "&Pis e Cofins"
         Begin VB.Menu MnuLivPisCofinsForPro 
            Caption         =   "&Cadastro de Alíquotas-Fornecedores x Produtos"
         End
         Begin VB.Menu MnuLivPisCofins 
            Caption         =   "&Controle de Débito e Crédito"
         End
         Begin VB.Menu MnuLivPis 
            Caption         =   "&Resumo de Apuração"
         End
      End
      Begin VB.Menu MnuLivSpedPisCofinsI 
         Caption         =   "&Sped Pis Cofins"
         Begin VB.Menu MnuLivSpedPisCofinsApurPis 
            Caption         =   "Apuração de Ajustes do Pis/Cofins"
         End
         Begin VB.Menu MnuLivSpedPisCofinsApur 
            Caption         =   "&Apuração de Bases"
         End
         Begin VB.Menu MnuLivSpedPisCofinsBaseCalc 
            Caption         =   "&Código Base de Calculo do Crédito"
         End
         Begin VB.Menu MnuLivSpedPisCofinsTipcred 
            Caption         =   "&Código de Tipo do Crédito"
         End
         Begin VB.Menu MnuLivSpedPisCofinsMov 
            Caption         =   "&Movimentação"
            Begin VB.Menu MnuLivSpedPisCofinsMovDupF 
               Caption         =   "&Duplicação do Bloco F"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMov0111 
               Caption         =   "&Registro 0111-Receita Bruta Mensal"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMovF100 
               Caption         =   "&Registro F100-Atribuições e Créditos"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMovF120 
               Caption         =   "&Registro F120-Encargos de Depreciação"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMovF130 
               Caption         =   "&Registro F130-Aquisição/Contribuição"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMovF150 
               Caption         =   "&Registro F150-Estoque de Abertura"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMovF550 
               Caption         =   "&Registro F550-Consolidação das Operações com Base no Lucro Presumido"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMovF600 
               Caption         =   "&Registro F600-Contribuição Retida na Fonte"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMovF700 
               Caption         =   "&Registro F700-Deduções Diversas"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMovF800 
               Caption         =   "&Registro F800-Incorporação,Fusão e Cisão"
            End
            Begin VB.Menu MnuLivSpedPisCofinsMov1100 
               Caption         =   "&Registro 1100/1500-Controle de Crédito Fiscais"
            End
         End
         Begin VB.Menu MnuLivSpedPisCofinsClasCred 
            Caption         =   "&Vínculos de Classe de Credito"
         End
      End
      Begin VB.Menu MnuCadTipoMovimento 
         Caption         =   "&Tipos de Movimentos"
      End
   End
   Begin VB.Menu MnuRelatorio 
      Caption         =   "&Relatórios"
      Begin VB.Menu MnuPisCofins 
         Caption         =   "&Pis e Cofins"
         Begin VB.Menu MnuLivRelPisCofins 
            Caption         =   "&Diversos"
         End
         Begin VB.Menu MnuLivRelPisCofinsCfop 
            Caption         =   "&Diversos - Cfop"
         End
      End
      Begin VB.Menu MnuLivRelApuracao 
         Caption         =   "&Registro de Apuração"
      End
      Begin VB.Menu MnuLivRelSpedPisCofins 
         Caption         =   "&Sped Pis Cofins"
         Begin VB.Menu MnuLivRelSpedPisCofinsCst 
            Caption         =   "&Operações por CST"
         End
      End
   End
   Begin VB.Menu MnuOperacional 
      Caption         =   "&Operacionais"
      Begin VB.Menu MnuLivOpeArq 
         Caption         =   "&Arquivos Magnéticos"
         Begin VB.Menu Sintegra 
            Caption         =   "&Sintegra"
         End
         Begin VB.Menu MnuLivSped 
            Caption         =   "&Sped Fiscal"
         End
         Begin VB.Menu MnuLivSpedPisCofins 
            Caption         =   "&Sped Pis Cofins"
         End
      End
      Begin VB.Menu MnuLivOperTxRx 
         Caption         =   "&Integração com Terceiros"
         Begin VB.Menu MnuLivOperTxRxCad 
            Caption         =   "&Cadastros Básicos"
            Begin VB.Menu MnuEstGems 
               Caption         =   "&GEMS-Gerador Entradas/Movimentações/Saídas"
            End
            Begin VB.Menu MnuVendaPedido 
               Caption         =   "&Pedidos de Vendas"
            End
            Begin VB.Menu MnuVendaEcf 
               Caption         =   "&Vendas de ECFs"
            End
         End
         Begin VB.Menu LinhaIntegracao1 
            Caption         =   "-"
         End
         Begin VB.Menu MnuContOperRxSuperus 
            Caption         =   "&Importação"
            Begin VB.Menu MnuLivOperRxSimusAuditoria 
               Caption         =   "&Auditoria"
            End
            Begin VB.Menu MnuLivOperRxSimus 
               Caption         =   "&Integração Simus"
            End
            Begin VB.Menu MnuLivOperRxSuperus 
               Caption         =   "&Superus"
            End
         End
      End
      Begin VB.Menu MnuLivOperLibSuperus 
         Caption         =   "&Liberação de Importações"
      End
      Begin VB.Menu Linha001 
         Caption         =   "-"
      End
      Begin VB.Menu MnuCadClienteCnpjIe 
         Caption         =   "&Verificar Cnpj e IE de Clientes/Destinatário"
      End
      Begin VB.Menu MnuCadFornecedorCnpjIe 
         Caption         =   "&Verificar Cnpj e IE de Fornecedores"
      End
   End
   Begin VB.Menu MnuMenu 
      Caption         =   "&Menu"
   End
   Begin VB.Menu MnuSobre 
      Caption         =   "&Sobre"
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Ativar As String
Private Sub MDIForm_Load()
     AtivarMdi
     Me.Show
    '******************************************************************************************
    '******************************************************************************************
    '******************************************************************************************
    Screen.MousePointer = 0
    '******************************************************************************************
    CmdWorkEmp.SetFocus
    '******************************************************************************************
    If Val(Right(ServicoLoja, 2)) = 0 Then
       ServicoLoja = ServicoLoja + TblWorkEmp("Empresa")
    End If
    '******************************************************************************************
    AbrirLiberacao
    VerificaAcesso
    Ativar = "Sair"
    Sair = False
    '******************************************************************************************
    Screen.MousePointer = 0
    '******************************************************************************************
    SQL = " SELECT Cnpj FROM CadEmpresa WHERE Codigo = '01'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Cnpj") <> "00.000.000/0001-91" Then
        If SenhaSuperus(TblWorkEmp("Empresa"), "56") = False Then
            MsgBox "MÓDULO NÃO AUTORIZADO !!!", vbCritical, "Atenção"
            Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\Menu\Menu.Exe"
            Unload Me
            Exit Sub
        End If
    End If
    Set TblCons = Nothing
    '******************************************************************************************
    CmdWorkEmp.SetFocus
End Sub
Private Sub MDIForm_Resize()
    CmdSair.Left = MDIForm1.Width - 700
End Sub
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
Private Sub MDIForm_Unload(Cancel As Integer)
    On Error GoTo 1000
    Arquivo.Close
    Set Arquivo = Nothing
    Set TblCons = Nothing
    Set TblEmpresa = Nothing
    If Ativar = "Sair" Then
        If ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Livro\Livro.Vbp") Then Exit Sub
        If ArquivExiste("C:\LINNER\Libera.Sen") Then Kill "C:\LINNER\Libera.Sen"
        Unload Me
        Exit Sub
    Else
        Open "C:\LINNER\Libera.Sen" For Output As 1
        Print #1, Usuariooracle
        Print #1, SenhaOracle
        Print #1, ServicoOracle
        Close #1
        Arq = Ativar
        RetVal = Shell(Arq, vbNormalFocus)
        Exit Sub
    End If
1000
    End
End Sub
'*************************************************************************************
'***************************   CHAMADAS DE PROGRAMAS  ********************************
'***********************************  PADRAO  ****************************************
'*************************************************************************************
Private Sub CmdWorkEmp_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Data e Empresa de Serviço"
    StatusBar1.Panels(1).Picture = CmdWorkEmp.Picture
End Sub
Private Sub CmdWorkEmp_Click()
    FrmMnuWorkEmp.Show
End Sub
Private Sub DAPI_Click()
    FrmLivDapi.Show
End Sub
Private Sub MnuLivGia_Click()
    FrmLivGia.Show
End Sub
Private Sub MnuLivGiaRj_Click()
    FrmLivGiaRJ.Show
End Sub
Private Sub MnuLivOperLibSuperus_Click()
    On Error Resume Next
    frmLivOperLibSuperus.Show
End Sub
Private Sub MnuLivRelDipam_Click()
    Ms = "ICMS/SP - Informações para a DIPAM dentro da Nova Gia" + Chr(13)
    Ms = Ms + "Regulamentação - Portaria CAT nº 45 de 11/06/2001" + Chr(13) + Chr(13)
    Ms = Ms + "A partir de janeiro de 2001 todos os dados necessários para apuração" + Chr(13)
    Ms = Ms + "apuração do Índice de Participação dos Munícipios na Arrecadação," + Chr(13)
    Ms = Ms + "que antes era realizado através da DIPAM, foram incorporados à Nova Gia." + Chr(13)
    Ms = Ms + "Desta forma, a DIPAM para o ano base 2001será extinta." + Chr(13)
    Ms = Ms + "Entretanto, os contribuintes deveriam estar atentos para o campo DIPAM" + Chr(13)
    Ms = Ms + "dentro do programa gerador da Nova Gia, e o seu correto preenchimento." + Chr(13)
    MsgBox Ms, vbExclamation, "Atenção, Não mais Obrigatório ..."
End Sub
Private Sub MnuLivSpedPisCofins_Click()
    On Error Resume Next
    FrmLivSpedPisCofins.Show
End Sub
Private Sub CmdLivSpedPisCofins_Click()
   On Error Resume Next
   FrmLivSpedPisCofins.Show
End Sub
Private Sub CmdLivSpedPisCofins_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do Sped PisCofins"
   StatusBar1.Panels(1).Picture = CmdLivSpedPisCofins.Picture
End Sub
Private Sub MnuLivSpedPisCofinsApur_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsApur.Show
End Sub
Private Sub MnuLivSpedPisCofinsApurPis_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsApurPis.Show
End Sub
Private Sub MnuLivSpedPisCofinsBaseCalc_Click()
    On Error Resume Next
    FrmLivsPedPisCofinsBaseCalc.Show
End Sub
Private Sub MnuLivSpedPisCofinsTipcred_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsTipCred.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovDupF_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsMovDupF.Show
End Sub
Private Sub MnuLivSpedPisCofinsMov0111_Click()
    On Error Resume Next
    FrmLivSpedPisCofins0111.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF100_Click()
    On Error Resume Next
    FrmLivsPedPisCofinsF100.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF120_Click()
    On Error Resume Next
    FrmLivsPedPisCofinsF120.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF130_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF130.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF150_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF150.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF550_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF550.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF600_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF600.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF700_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF700.Show
End Sub
Private Sub MnuLivSpedPisCofinsMovF800_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsF800.Show
End Sub
Private Sub MnuLivSpedPisCofinsMov1100_Click()
    On Error Resume Next
    FrmLivSpedPisCofins1100.Show
End Sub
Private Sub MnuLivSpedPisCofinsClasCred_Click()
    On Error Resume Next
    FrmLivSpedPisCofinsClasCred.Show
End Sub
'*************************************************************************************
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
'*************************************************************************************
Private Sub MnuMenu_Click()
    CmdMenu_Click
End Sub
Private Sub CmdMenu_Click()
    Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\Menu\Menu.Exe"
    If Not ArquivExiste(Ativar) Then
       Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\StorePro\StorePro.Exe"
    End If
    If Not ArquivExiste(Ativar) Then
       Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\Store\Store.Exe"
    End If
    Unload Me
End Sub
Private Sub CmdMenu_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Sistema Integrado - Menu"
   StatusBar1.Panels(1).Picture = CmdMenu.Picture
End Sub
'*************************************************************************************
'***************************   CHAMADAS DE PROGRAMAS  ************************************
'*************************************************************************************
'*************************************************************************************
Private Sub MnuLivCadEmpresa_Click()
    FrmLivCadEmpresa.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCodApuracao_Click()
    FrmLivCodApuracao.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCFOP_Click()
    FrmLivCFOP.Show
End Sub
'******************************************************************************************
Private Sub MnuLivECF_Click()
    FrmLivEcf.Show
End Sub
'*************************************************************************************
Private Sub MnuLivApuracao_Click()
    FrmLivResumoApuracao.Show
End Sub
'*************************************************************************************
Private Sub CmdLivCiapCaf_Click()
   FrmLivCiapCaf.Show
End Sub
Private Sub CmdLivCiapCaf_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Cadastro do CIAP Bens e Calculos"
   StatusBar1.Panels(1).Picture = CmdLivCiapCaf.Picture
End Sub
Private Sub MnuLivCiapCaf_Click()
    FrmLivCiapCaf.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCiapFator_Click()
    FrmLivCiapFator.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCiapMov_Click()
    FrmLivCiapMov.Show
End Sub
'*************************************************************************************
Private Sub MnuLivCiapTipo_Click()
    FrmLivCiapTipo.Show
End Sub
'*************************************************************************************
Private Sub MnuCadDestinatario_Click()
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
       FrmCadDestinatario.Show
    Else
       FrmCadCliente.Show
    End If
End Sub
'*************************************************************************************
Private Sub MnuLivDepartamento_Click()
    FrmLivDepartamento.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDepartamentoServ_Click()
    FrmLivDepartamentoServ.Show
End Sub
'*************************************************************************************
Private Sub MnuCadFornecedor_Click()
    FrmCadFornecedor.Show
End Sub
'*************************************************************************************
Private Sub MnuCadMunicipio_Click()
    FrmCadMunicipio.Show
End Sub
'*************************************************************************************
Private Sub MnuCadTipoMovimento_Click()
    FrmCadTipoMovimento.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstCons_Click()
     FrmLivEstConsulta.Show
End Sub
'*************************************************************************************
Private Sub MnuLivConsFornecedor_Click()
    FrmLivConsFornecedor.Show
End Sub
'*************************************************************************************
Private Sub MnuLivConsProduto_Click()
    FrmLivConsProduto.Show
End Sub
'*************************************************************************************
Private Sub MnuLivValidadorFiscal_Click()
    FrmLivValidadorFiscal.Show
End Sub
'*************************************************************************************
Private Sub MnuLivParametro_Click()
    FrmLivParametro.Show
End Sub
'*************************************************************************************
Private Sub MnuLivPis_Click()
    FrmLivPis.Show
End Sub
'*************************************************************************************
Private Sub MnuLivPisCofinsForPro_Click()
    FrmLivPisCofinsForPro.Show
End Sub
'*************************************************************************************
Private Sub MnuLivPisCofins_Click()
   FrmLivPisCofins.Show
End Sub
Private Sub CmdLivPisCofins_Click()
   FrmLivPisCofins.Show
End Sub
Private Sub CmdLivPisCofins_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Cadastro de Crédito e Débito de Pis e Cofins"
   StatusBar1.Panels(1).Picture = CmdLivPisCofins.Picture
End Sub
'*************************************************************************************
Private Sub CmdLivRelApuracao_Click()
   FrmLivRelApuracao.Show
End Sub
Private Sub CmdLivRelApuracao_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Registro de Apuracao"
   StatusBar1.Panels(1).Picture = CmdLivRelApuracao.Picture
End Sub
Private Sub MnuLivRelApuracao_Click()
   FrmLivRelApuracao.Show
End Sub
'*************************************************************************************
Private Sub CmdLivRelEntrada_Click()
   FrmLivRelEntrada.Show
End Sub
Private Sub CmdLivRelEntrada_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Registro de Entrada"
   StatusBar1.Panels(1).Picture = CmdLivRelEntrada.Picture
End Sub
Private Sub MnuLivRelEntrada_Click()
   FrmLivRelEntrada.Show
End Sub
'*************************************************************************************
Private Sub CmdLivRelSaida_Click()
   FrmLivRelSaida.Show
End Sub
Private Sub CmdLivRelSaida_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Registro de Saídas"
   StatusBar1.Panels(1).Picture = CmdLivRelSaida.Picture
End Sub
Private Sub MnuLivRelSaida_Click()
    FrmLivRelSaida.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelSpedPisCofinsCst_Click()
    FrmLivRelSpedPisCofinsCst.Show
End Sub
'*************************************************************************************
'***************************   ESTOQUES   ********************************************
'*************************************************************************************
Private Sub MnuLivProdutoAgrupar_Click()
    FrmLivProdutoAgrupar.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstConsulta_Click()
    FrmLivEstConsulta.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstMod3_Click()
    FrmLivEstMod3.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstMod7_Click()
    FrmLivEstMod7.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstMod7BaseFisico_Click()
    FrmLivEstMod7BaseFisico.Show
End Sub
'*************************************************************************************
Private Sub MnuEstGemsVendaEcfTx_Click()
    On Error Resume Next
    FrmLivVendaEcfGemsTxSd.Show
End Sub
'*************************************************************************************
Private Sub MnuEstGemsVendaPedTx_Click()
    FrmLivVendaPedGemsTxSd.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstMov_Click()
    FrmLivEstMovimento.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstAgrupar_Click()
    On Error Resume Next
    FrmLivEstAgrupar.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstEfetivar_Click()
    On Error Resume Next
    FrmLivEstEfetivar.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstGemsEfetEstoque_Click()
    On Error Resume Next
    FrmLivEstGemsEfetEstoque.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstInv_Click()
    FrmLivEstInv.Show
End Sub
'*************************************************************************************
Private Sub MnuCadProdutoPlanilha_Click()
    FrmCadProdutoPlanilha.Show
End Sub
'*************************************************************************************
Private Sub MnuLivEstVerifica_Click()
    FrmLivEstVerifica.Show
End Sub
'*************************************************************************************
'************************** RELATORIOS ***********************************************
'*************************************************************************************
Private Sub CmdLivBloqueio_Click()
   FrmLivBloqueio.Show
End Sub
Private Sub CmdLivBloqueio_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Bloquear Manutenção de Registros"
   StatusBar1.Panels(1).Picture = CmdLivBloqueio.Picture
End Sub
Private Sub MnuLivBloqueio_Click()
   FrmLivBloqueio.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDiferenca_Click()
   FrmLivDiferenca.Show
End Sub
'*************************************************************************************
Private Sub MnuLivTxTerceiros_Click()
    FrmLivTxTerceiros.Show
End Sub
'*************************************************************************************
Private Sub MnuLivTxGemsDos_Click()
   FrmLivTxGemsDos.Show
End Sub
'*************************************************************************************
Private Sub MnuLivTxPedidoDos_Click()
   FrmLivTxPedidoDos.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCabec_Click()
    FrmLivRelCabec.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelCartaCorrecao_Click()
   FrmLivRelCartaCorrecao.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelTermo_Click()
   FrmLivTermo.Show
End Sub
'*************************************************************************************
Private Sub MnuCadClienteCnpjIe_Click()
    FrmCadClienteCnpjIe.Show
End Sub
'*************************************************************************************
Private Sub MnuCadFornecedorCnpjIe_Click()
    FrmCadFornecedorCnpjIe.Show
End Sub
'*************************************************************************************
Private Sub MnuCodPessoas_Click()
    FrmCodPessoas.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelECFMapa_Click()
   FrmLivRelEcfMapa.Show
End Sub
'*************************************************************************************
Private Sub MnuRelLivEstMovimento_Click()
  FrmRelLivEstMovimento.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelDivEcf_Click()
   FrmLivRelDiversosEcf.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelDivEntrada_Click()
   FrmLivRelDiversosEntrada.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelDivSaida_Click()
   FrmLivRelDiversosSaida.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofins_Click()
   FrmLivRelPisCofins.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofinsCfop_Click()
    FrmLivRelPisCofinsCfop.Show
End Sub
'*************************************************************************************
Private Sub MnuLivRelPisCofinsTMClick()
   FrmLivRelPisCofinsTM.Show
End Sub
'*************************************************************************************
Private Sub CmdLivGIA_Click()
   FrmLivGia.Show
End Sub
Private Sub CmdLivGIA_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração da GIA"
   StatusBar1.Panels(1).Picture = CmdLivGia.Picture
End Sub
'*************************************************************************************
Private Sub CmdLivNfPta_Click()
   FrmLivNfPta.Show
End Sub
Private Sub CmdLivNfPta_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração da Nota Fiscal Paulista"
   StatusBar1.Panels(1).Picture = CmdLivNFPta.Picture
End Sub
Private Sub MnuLivNfPta_Click()
   FrmLivNfPta.Show
End Sub
'*************************************************************************************
Private Sub MnuLivSintegra_Click()
   On Error Resume Next
   FrmLivSintegra.Show
End Sub
Private Sub CmdLivSintegra_Click()
   On Error Resume Next
   FrmLivSintegra.Show
End Sub
Private Sub CmdLivSintegra_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do SINTEGRA"
   StatusBar1.Panels(1).Picture = CmdLivSintegra.Picture
End Sub
'*************************************************************************************
Private Sub Sintegra_Click()
    On Error Resume Next
    FrmLivSintegra.Show
End Sub
'*************************************************************************************
Private Sub MnuLivSped_Click()
   On Error Resume Next
   FrmLivSped.Show
End Sub
Private Sub CmdLivSped_Click()
   On Error Resume Next
   FrmLivSped.Show
End Sub
Private Sub CmdLivSped_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Geração do Sped Fiscal"
   StatusBar1.Panels(1).Picture = CmdLivSped.Picture
End Sub
'*************************************************************************************
Private Sub MnuLivOpeArqCat44_Click()
   On Error Resume Next
   FrmLivOpeArqCat44.Show
End Sub
'*************************************************************************************
Private Sub MnuLivOpeRelCat44_Click()
   On Error Resume Next
   FrmLivOpeRelCat44.Show
End Sub
'*************************************************************************************
Private Sub MnuLivDsn_Click()
   On Error Resume Next
   FrmLivDsn.Show
End Sub
Private Sub CmdLivDsn_Click()
   On Error Resume Next
   FrmLivDsn.Show
End Sub
Private Sub CmdLivDsn_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   StatusBar1.Panels(1) = "Seleciona Declaração do Simples Nacional-Portaria CAT 16/02/2009"
   StatusBar1.Panels(1).Picture = CmdLivSintegra.Picture
End Sub
'*************************************************************************************
'*********************** INTEGRAÇÃO TERCEIROS ****************************************
'*************************************************************************************
Private Sub MnuVendaEcf_Click()
    FrmVendaEcf.Show
End Sub
'*************************************************************************************
Private Sub MnuEstGems_Click()
    Flag51 = False
    FrmEstGems.Show
End Sub
'*************************************************************************************
Private Sub MnuVendaPedido_Click()
    FrmVendaPedido.Show
End Sub
'*************************************************************************************
Private Sub MnuLivOperRxSimusAuditoria_Click()
    FrmLivOperRxSimusAuditoria.Show
End Sub
'*************************************************************************************
Private Sub MnuLivOperRxSimus_Click()
    On Error Resume Next
    FrmLivOperRxSimus.Show
End Sub
'*************************************************************************************
Private Sub MnuLivOperRxSuperus_Click()
    On Error Resume Next
    FrmLivOperRxSuperus.Show
End Sub
Private Sub CmdLivOperRxSuperus_Click()
    On Error Resume Next
    FrmLivOperRxSuperus.Show
End Sub
Private Sub CmdLivOperRxSuperus_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Integração Superus"
    StatusBar1.Panels(1).Picture = CmdLivOperRxSuperus.Picture
End Sub
Private Sub VerificaAcesso()
    Dim Frm(100) As String
    Dim FrmNome(100) As String
    ' ********  PROGRAMAS **********
    A = 0
    
    A = A + 1: Frm(A) = "LivCadEmpresa":             FrmNome(A) = "Livros-Cadastro de Empresa-Dados Fiscais"
    A = A + 1: Frm(A) = "LivCfop":                            FrmNome(A) = "Cadastro Fiscal-CFOP(Cod.Fiscal de Operações)"
    
    A = A + 1: Frm(A) = "LivCodApuracao":            FrmNome(A) = "Livros-Códigos de Apurações Físcais/Sped"
    
    A = A + 1: Frm(A) = "CadMunicipio":              FrmNome(A) = "Cadastro de Municipios"
    A = A + 1: Frm(A) = "CadTipoMovimento":          FrmNome(A) = "Cadastro de Tipos de Movimentos"
    A = A + 1: Frm(A) = "LivSpedPisCofins":          FrmNome(A) = "Livros-Sped Pis e Cofins"
    
        
    A = A + 1: Frm(A) = "LivPisCofinsForPro":        FrmNome(A) = "Livros-Cadastro de Alíquotas-Produtos x Fornecedores"
    A = A + 1: Frm(A) = "LivParametro":              FrmNome(A) = "Livros-LivParametro"
    A = A + 1: Frm(A) = "LivPis":                    FrmNome(A) = "Livros-Resumo de Apuração"
    A = A + 1: Frm(A) = "LivPisCofins":              FrmNome(A) = "Livros-Controle de Débito e Credito de Pis/Cofins"
    A = A + 1: Frm(A) = "LivPisCofinsPauta":         FrmNome(A) = "Livros-Controle de Débito e Credito de Pis/Cofins-Pauta"
        
    A = A + 1: Frm(A) = "LivRelSaida":               FrmNome(A) = "Livros-LivRelSaida"
    A = A + 1: Frm(A) = "LivRelEntrada":             FrmNome(A) = "Livros-LivRelEntrada"
    
    A = A + 1: Frm(A) = "LivRelApuracao":            FrmNome(A) = "Livros-Relatório de Apuração de Icms"
    
    A = A + 1: Frm(A) = "LivRelPisCofins":           FrmNome(A) = "Livros-Relatórios Diversos Pis e Cofins"
    A = A + 1: Frm(A) = "LivRelPisCofinsCfop":       FrmNome(A) = "Livros-Relatórios Diversos CFOP Pis e Cofins"
    
    A = A + 1: Frm(A) = "CadFornecedorCnpjIe":       FrmNome(A) = "Cadastro Operacionais-Verificar Cnpj e IE de Fornecedores"
    A = A + 1: Frm(A) = "CadClienteCnpjIe":          FrmNome(A) = "Cadastro Operacionais-Verificar Cnpj e IE de Clientes"
    
    
    A = A + 1: Frm(A) = "LivSped":                   FrmNome(A) = "Livros-Geração do Sped Fiscal"
    
    '*************************************************************************************
    '*********************** INTEGRAÇÃO TERCEIROS ****************************************
    '*************************************************************************************
    A = A + 1: Frm(A) = "VendaEcf":                  FrmNome(A) = "Vendas-Cadastro de Vendas ECF"
    A = A + 1: Frm(A) = "EstGems":                   FrmNome(A) = "Estoque-Movimentação Cadastro de GEMS"
    A = A + 1: Frm(A) = "VendaPedido":               FrmNome(A) = "Vendas-Cadastro de Pedidos de Vendas"
    A = A + 1: Frm(A) = "LivOperRxSuperus":          FrmNome(A) = "Livros-Importação Superus"
    '*************************************************************************************
    Formulario = A
    '*************************************************************************************
    MnuLivCadEmpresa.Enabled = False
    MnuLivCodApuracao.Enabled = False: MnuLivApuracao.Enabled = False
    MnuLivCFOP.Enabled = False
    
    
    MnuCadMunicipio.Enabled = False
    MnuCadTipoMovimento.Enabled = False
    
    MnuLivECF.Enabled = False
    
    MnuLivSpedPisCofinsMovDupF.Enabled = False
    MnuLivSpedPisCofins.Enabled = False
    MnuLivSpedPisCofinsApur.Enabled = False
    MnuLivSpedPisCofinsApurPis.Enabled = False
    MnuLivSpedPisCofinsBaseCalc.Enabled = False
    MnuLivSpedPisCofinsTipcred.Enabled = False
    MnuLivSpedPisCofinsMov0111.Enabled = False
    MnuLivSpedPisCofinsMovF100.Enabled = False
    MnuLivSpedPisCofinsMovF120.Enabled = False
    MnuLivSpedPisCofinsMovF130.Enabled = False
    MnuLivSpedPisCofinsMovF150.Enabled = False
    MnuLivSpedPisCofinsMovF550.Enabled = False
    MnuLivSpedPisCofinsMovF600.Enabled = False
    MnuLivSpedPisCofinsMovF700.Enabled = False
    MnuLivSpedPisCofinsMovF800.Enabled = False
    MnuLivSpedPisCofinsMov1100.Enabled = False
    MnuLivSpedPisCofinsClasCred.Enabled = False
    MnuLivRelSpedPisCofinsCst.Enabled = False
    
    
    
    MnuLivPisCofinsForPro.Enabled = False
    MnuLivParametro.Enabled = False
    MnuLivPis.Enabled = False
    MnuLivPisCofins.Enabled = False: CmdLivPisCofins.Visible = False
    MnuLivRelApuracao.Enabled = False: CmdLivRelApuracao.Visible = False
    
    MnuLivRelPisCofins.Enabled = False
    MnuLivRelPisCofinsCfop.Enabled = False
    
    MnuCadFornecedorCnpjIe.Enabled = False
    MnuCadClienteCnpjIe.Enabled = False
    
    MnuLivSped.Enabled = False: CmdLivSped.Visible = False
    MnuLivSpedPisCofins.Enabled = False: CmdLivSpedPisCofins.Visible = False
    
    '*************************************************************************************
    '*********************** INTEGRAÇÃO TERCEIROS ****************************************
    '*************************************************************************************
    MnuVendaEcf.Enabled = False
    MnuEstGems.Enabled = False
    MnuVendaPedido.Enabled = False
    MnuLivOperRxSuperus.Enabled = False: MnuLivOperRxSimus.Enabled = False: MnuLivOperRxSimusAuditoria.Enabled = False: CmdLivOperRxSuperus.Visible = False
    '*************************************************************************************
    CmdPos = 0
    GoTo 10
    
Ativa:
    ' ********  A T I V A **********
    If Programa = UCase("LivCadEmpresa") Then MnuLivCadEmpresa.Enabled = True: MnuLivCadEmpresa.Enabled = True
    If Programa = UCase("LivCodApuracao") Then MnuLivCodApuracao.Enabled = True: MnuLivApuracao.Enabled = True
    If Programa = UCase("LivCFOP") Then MnuLivCFOP.Enabled = True
    
    If Programa = UCase("CadTipoMovimento") Then MnuCadTipoMovimento.Enabled = True
    If Programa = UCase("CadDestinatario") Then MnuCadDestinatario.Enabled = True
    If Programa = UCase("CadFornecedor") Then MnuCadFornecedor.Enabled = True
    If Programa = UCase("CadMunicipio") Then MnuCadMunicipio.Enabled = True
    If Programa = UCase("LivEcf") Then MnuLivECF.Enabled = True
    If Programa = UCase("LivDepartamento") Then MnuLivDepartamento.Enabled = True
    If Programa = UCase("LivDepartamentoServ") Then MnuLivDepartamentoServ.Enabled = True
    
    If Programa = UCase("LivSpedPisCofins") Then
        MnuLivSpedPisCofinsMovDupF.Enabled = True
        MnuLivSpedPisCofins.Enabled = True
        MnuLivSpedPisCofinsApur.Enabled = True
        MnuLivSpedPisCofinsApurPis.Enabled = True
        MnuLivSpedPisCofinsBaseCalc.Enabled = True
        MnuLivSpedPisCofinsTipcred.Enabled = True
        MnuLivSpedPisCofinsMov0111.Enabled = True
        MnuLivSpedPisCofinsMovF100.Enabled = True
        MnuLivSpedPisCofinsMovF120.Enabled = True
        MnuLivSpedPisCofinsMovF130.Enabled = True
        MnuLivSpedPisCofinsMovF150.Enabled = True
        MnuLivSpedPisCofinsMovF550.Enabled = True
        MnuLivSpedPisCofinsMovF600.Enabled = True
        MnuLivSpedPisCofinsMovF700.Enabled = True
        MnuLivSpedPisCofinsMovF800.Enabled = True
        MnuLivSpedPisCofinsMov1100.Enabled = True
        MnuLivSpedPisCofinsClasCred.Enabled = True
        MnuLivRelSpedPisCofinsCst.Enabled = True
    End If
    
    If Programa = UCase("LivProdutoAgrupar") Then MnuLivProdutoAgrupar.Enabled = True: MnuLivEstAgrupar.Enabled = True
    If Programa = UCase("LivEstConsulta") Then MnuLivEstConsulta.Enabled = True: MnuLivEstCons.Enabled = True
    If Programa = UCase("LivEstMod3") Then MnuLivEstMod3.Enabled = True
    If Programa = UCase("LivEstMod7") Then MnuLivEstMod7.Enabled = True
    If Programa = UCase("LivEstMod7BaseFisico") Then MnuLivEstMod7BaseFisico.Enabled = True
    If Programa = UCase("LivEstMov") Then MnuLivEstMov.Enabled = True: MnuLivEstGemsEfetEstoque.Enabled = True: MnuRelLivEstMovimento.Enabled = True
    If Programa = UCase("LivEstEfetivar") Then MnuLivEstEfetivar.Enabled = True
    If Programa = UCase("EstGemsVendaEcfTx") Then MnuEstGemsVendaEcfTx.Enabled = True
    If Programa = UCase("EstGemsVendaPedTx") Then MnuEstGemsVendaPedTx.Enabled = True
    If Programa = UCase("LivEstInv") Then MnuLivEstInv.Enabled = True
    If Programa = UCase("CadProdutoPlanilha") Then MnuCadProdutoPlanilha.Enabled = True
    If Programa = UCase("LivEstVerifica") Then MnuLivEstVerifica.Enabled = True
      
    If Programa = UCase("LivPisCofinsForPro") Then MnuLivPisCofinsForPro.Enabled = True
    If Programa = UCase("LivParametro") Then MnuLivParametro.Enabled = True
    If Programa = UCase("LivPis") Then MnuLivPis.Enabled = True
    If Programa = UCase("LivPisCofins") Then MnuLivPisCofins.Enabled = True: CmdLivPisCofins.Visible = True
    If Programa = UCase("LivRelApuracao") Then MnuLivRelApuracao.Enabled = True: CmdLivRelApuracao.Visible = True
    If Programa = UCase("LivRelECFMapa") Then MnuLivRelECFMapa.Enabled = True
    If Programa = UCase("LivRelCartaCorrecao") Then MnuLivRelCartaCorrecao.Enabled = True
    If Programa = UCase("LivRelTermo") Then MnuLivRelTermo.Enabled = True
    If Programa = UCase("LivRelDivEcf") Then MnuLivRelDivEcf.Enabled = True
    If Programa = UCase("LivRelDivEntrada") Then MnuLivRelDivEntrada.Enabled = True
    If Programa = UCase("LivRelDivSaida") Then MnuLivRelDivSaida.Enabled = True
    If Programa = UCase("LivRelPisCofins") Then MnuLivRelPisCofins.Enabled = True
    If Programa = UCase("LivRelPisCofinsCfop") Then MnuLivRelPisCofinsCfop.Enabled = True
    If Programa = UCase("LivGia") Then MnuLivGia.Enabled = True: CmdLivGia.Visible = True
    
    
    If Programa = UCase("LivRelPisCofinsCfop") Then MnuCadFornecedorCnpjIe.Enabled = True
    If Programa = UCase("LivRelPisCofinsGems") Then MnuCadClienteCnpjIe.Enabled = True

    
    
        
    
    
    If EmpresaUF = "SP" Then
        If Programa = UCase("LivNFPta") Then MnuLivNFPta.Enabled = True: CmdLivNFPta.Visible = True
    End If
    If Programa = UCase("LivSintegra") Then MnuLivSintegra.Enabled = True: CmdLivSintegra.Visible = True
    If Programa = UCase("LivSped") Then
        MnuLivSped.Enabled = True: CmdLivSped.Visible = True
        MnuLivSpedPisCofins.Enabled = True: CmdLivSpedPisCofins.Visible = True
    End If
    If Programa = UCase("LivOpeArqCat44") Then MnuLivOpeArqCat44.Enabled = True
    If Programa = UCase("LivOpeRelCat44") Then MnuLivOpeRelCat44.Enabled = True
    If Programa = UCase("LivDsn") Then MnuLivDsn.Enabled = True: CmdLivDsn.Visible = True
    '*************************************************************************************
    '*********************** INTEGRAÇÃO TERCEIROS ****************************************
    '*************************************************************************************
    If Programa = UCase("VendaEcf") Then MnuVendaEcf.Enabled = True
    If Programa = UCase("EstGems") Then MnuEstGems.Enabled = True
    If Programa = UCase("VendaPedido") Then MnuVendaPedido.Enabled = True
    If Programa = UCase("LivOperRxSuperus") Then
        MnuLivOperRxSuperus.Enabled = True
        MnuLivOperRxSimus.Enabled = True
        MnuLivOperRxSimusAuditoria.Enabled = True
        CmdLivOperRxSuperus.Visible = True
    End If
    '*************************************************************************************
    Return
10
    ' ***** CADASTRAR PROGRAMA *****
    For A = 1 To Formulario
        Programa = UCase(Frm(A))
        ProgramaNome = UCase(FrmNome(A))
        SQL = "SELECT Codigo FROM MnuPrograma WHERE Codigo = " + MSqlStr(Programa)
        SQLExecutar SQL
        Set TblCons = Comando.Execute
        If TblCons.EOF Then
            SQL = "INSERT INTO MnuPrograma(Codigo, Nome)"
            SQL = SQL + " VALUES( "
            SQL = SQL + MSqlStr(Programa) + ", "
            SQL = SQL + MSqlStr(ProgramaNome) + ") "
            SQLExecutar (SQL)
            Comando.Execute
        End If
        Set TblCons = Nothing
        ' ***** AJUSTAR DESCRIÇÃO  *****
        If Len(Trim(ProgramaNome)) <> 0 Then
            SQL = "UPDATE MnuPrograma SET "
            SQL = SQL + " Nome = " + MSqlStr(ProgramaNome)
            SQL = SQL + " WHERE  "
            SQL = SQL + " Codigo = " + MSqlStr(Programa)
            SQL = SQL + " AND  "
            SQL = SQL + " DECODE(Nome,NULL,' ',Nome)   <> " + MSqlStr(ProgramaNome)
            SQLExecutar (SQL)
            Comando.Execute
        End If
    Next A
    ' ************************************************************
    ' ********************  ACESSAR  *****************************
    ' ************************************************************
    SQL = "SELECT * FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(Usuariooracle) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Programa IN ("
    For A = 1 To Formulario
        Programa = UCase(Frm(A))
        SQL = SQL + MSqlStr(Programa)
        If A <> Formulario Then
            SQL = SQL + " ," + Chr(13)
        Else
            SQL = SQL + " )" + Chr(13)
        End If
    Next A
    SQL = SQL + " ORDER BY Programa"
    SQLExecutar SQL
    Set TblCons = Comando.Execute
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
    ' '******************************************************************************************
    ' **************  INTEGRACAO TERCEIROS  *****************************************************
    ' '******************************************************************************************
    MnuLivParametro.Visible = False
    ' '******************************************************************************************
    ' ********************  ALINHAR  ************************************************************
    ' '******************************************************************************************
    If CmdLivRelApuracao.Visible = True Then CmdLivRelApuracao.Left = CmdPos * 450: CmdPos = CmdPos + 1
    If CmdLivPisCofins.Visible = True Then CmdLivPisCofins.Left = CmdPos * 450: CmdPos = CmdPos + 1
    If CmdLivSintegra.Visible = True Then CmdLivSintegra.Left = CmdPos * 450: CmdPos = CmdPos + 1
    If CmdLivSped.Visible = True Then CmdLivSped.Left = CmdPos * 450: CmdPos = CmdPos + 1
    If CmdLivSpedPisCofins.Visible = True Then CmdLivSpedPisCofins.Left = CmdPos * 450: CmdPos = CmdPos + 1
    If CmdLivOperRxSuperus.Visible = True Then CmdLivOperRxSuperus.Left = CmdPos * 450: CmdPos = CmdPos + 1
End Sub

