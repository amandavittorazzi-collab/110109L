VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContLalurCfg 
   Caption         =   "Cadastro de Configuração do Lacs e Lalur"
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
   Icon            =   "FrmContLalurCfg.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   90
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtAliq_Csll 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   9900
         MaxLength       =   1
         TabIndex        =   10
         ToolTipText     =   "PJ Sujeita à Alíquota da CSLL de  (1)-9%  (2)-17%   (3)-20%"
         Top             =   1230
         Width           =   270
      End
      Begin VB.TextBox TxtAdicional 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5355
         MaxLength       =   16
         TabIndex        =   8
         Top             =   1230
         Width           =   1920
      End
      Begin VB.TextBox TxtCrc 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1900
         MaxLength       =   11
         TabIndex        =   12
         Top             =   2160
         Width           =   1450
      End
      Begin VB.TextBox TxtResultado 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1900
         MaxLength       =   13
         TabIndex        =   14
         Top             =   2490
         Width           =   1700
      End
      Begin VB.TextBox TxtCsll 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1900
         MaxLength       =   13
         TabIndex        =   16
         Top             =   2820
         Width           =   1700
      End
      Begin VB.TextBox TxtIrpj 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1900
         MaxLength       =   13
         TabIndex        =   18
         Top             =   3150
         Width           =   1700
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1900
         MaxLength       =   2
         TabIndex        =   2
         Top             =   880
         Width           =   420
      End
      Begin VB.TextBox TxtApuracao 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1900
         MaxLength       =   1
         TabIndex        =   6
         ToolTipText     =   "(M)ensal   (T)rimestral   (A)nual"
         Top             =   1230
         Width           =   250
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
         Picture         =   "FrmContLalurCfg.frx":0442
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
         Picture         =   "FrmContLalurCfg.frx":0B94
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
         Picture         =   "FrmContLalurCfg.frx":12E6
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
         Picture         =   "FrmContLalurCfg.frx":1A38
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
         Picture         =   "FrmContLalurCfg.frx":218A
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   5535
         TabIndex        =   27
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptApuracao 
         Caption         =   "Apuracao"
         Height          =   315
         Left            =   7360
         TabIndex        =   28
         Top             =   5220
         Width           =   1500
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10740
         Top             =   5490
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
         Left            =   90
         Top             =   5340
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
               Picture         =   "FrmContLalurCfg.frx":2724
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLalurCfg.frx":2A40
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLalurCfg.frx":2D5C
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLalurCfg.frx":3078
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLalurCfg.frx":3954
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLalurCfg.frx":3C70
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLalurCfg.frx":40C4
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLalurCfg.frx":4518
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLalurCfg.frx":4834
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   19
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContLalurCfg.frx":4B4E
      End
      Begin VB.Label LblAliq_Csll 
         Caption         =   "Aliq_Csll :"
         Height          =   255
         Left            =   9000
         TabIndex        =   9
         ToolTipText     =   "Quantidade de SCP da PJ - Sócio Ostensivo de SCP"
         Top             =   1230
         Width           =   885
      End
      Begin VB.Label LblAdicional 
         AutoSize        =   -1  'True
         Caption         =   "&Limite Mensal do Adicional de I.R. :"
         Height          =   210
         Left            =   2500
         TabIndex        =   7
         Top             =   1230
         Width           =   2475
      End
      Begin VB.Label LblCrc 
         AutoSize        =   -1  'True
         Caption         =   "&Crc :"
         Height          =   210
         Left            =   300
         TabIndex        =   11
         Top             =   2190
         Width           =   345
      End
      Begin VB.Label LblResultado 
         AutoSize        =   -1  'True
         Caption         =   "&Conta de Resultado :"
         Height          =   210
         Left            =   300
         TabIndex        =   13
         Top             =   2520
         Width           =   1500
      End
      Begin VB.Label LblCsll 
         AutoSize        =   -1  'True
         Caption         =   "&Conta de Csll :"
         Height          =   210
         Left            =   300
         TabIndex        =   15
         Top             =   2850
         Width           =   1035
      End
      Begin VB.Label LblIrpj 
         AutoSize        =   -1  'True
         Caption         =   "&Conta de Irpj :"
         Height          =   210
         Left            =   300
         TabIndex        =   17
         Top             =   3180
         Width           =   990
      End
      Begin VB.Label LblICDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   3870
         TabIndex        =   4
         Top             =   880
         Width           =   6315
      End
      Begin VB.Label LblIC 
         AutoSize        =   -1  'True
         Caption         =   "&Imp.Renda/CSLL :"
         Height          =   210
         Left            =   2500
         TabIndex        =   3
         Top             =   880
         Width           =   1275
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   300
         TabIndex        =   1
         Top             =   880
         Width           =   720
      End
      Begin VB.Label LblApuracao 
         AutoSize        =   -1  'True
         Caption         =   "&Apuração :"
         Height          =   210
         Left            =   300
         TabIndex        =   5
         Top             =   1230
         Width           =   810
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   150
         TabIndex        =   30
         Top             =   4770
         Width           =   10500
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
            Enabled         =   0   'False
            Object.Visible         =   0   'False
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
Attribute VB_Name = "FrmContLalurCfg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim EmpVinc As String
Dim TblContLalurCfg As Recordset
Dim TblContLalurCfgAux As Recordset
Dim Empresa As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    
    SQL = " SELECT MIN(Empresa) AS Codigo FROM CadEmpresaGrupo" + Chr(13)
    SQL = SQL + " WHERE Sistema = 'CONTABILIDADE'"
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    EmpVinc = TblConsEmp("Codigo")
    Set TblConsEmp = Nothing
        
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
    '****************************************************************************************************************************
    '                    HELP
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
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
    OptApuracao.Visible = False
    OptEmpresa.Value = False
    OptApuracao.Value = False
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
    TxtApuracao.Enabled = True
    TxtAdicional.Enabled = True
    TxtCrc.Enabled = True
    TxtAliq_Csll.Enabled = True
    TxtResultado.Enabled = True
    TxtCsll.Enabled = True
    TxtIrpj.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEmpresa.Enabled = False
    TxtApuracao.Enabled = False
    TxtAdicional.Enabled = False
    TxtCrc.Enabled = False
    TxtAliq_Csll.Enabled = False
    TxtResultado.Enabled = False
    TxtCsll.Enabled = False
    TxtIrpj.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblContLalurCfg.EOF Or TblContLalurCfg.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ContLalurCfg" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblContLalurCfg("Empresa"))
    Set TblContLalurCfgAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContLalurCfgAux("Empresa"))) Then TxtEmpresa = Trim(TblContLalurCfgAux("Empresa")) Else TxtEmpresa = TblWorkEmp("Empresa")
    If Not (IsNull(TblContLalurCfgAux("Apuracao"))) Then TxtApuracao = Trim(TblContLalurCfgAux("Apuracao")) Else TxtApuracao = ""
    If Not (IsNull(TblContLalurCfgAux("Adicional"))) Then TxtAdicional = Trim(TblContLalurCfgAux("Adicional")) Else TxtAdicional = ""
    Empresa = TxtEmpresa
    DispLblNavegacao
    LblICDescricao = "LALUR :(IR) Imposto de Renda       LACS:(CSLL) Contribuição Social Lucro Liquido"
    '********************************************************************************************************************************
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TxtEmpresa)
    Set TblContContador = AbreTabela.SqlSELECT(SQL)
    If Not (TblContContador.EOF) Then
        If Not (IsNull(TblContContador("Crc"))) Then TxtCrc = Trim(TblContContador("Crc")) Else TxtCrc = ""
        If Not (IsNull(TblContContador("Resultado"))) Then TxtResultado = Trim(TblContContador("Resultado")) Else TxtResultado = ""
        If Not (IsNull(TblContContador("Csll"))) Then TxtCsll = Trim(TblContContador("Csll")) Else TxtCsll = ""
        If Not (IsNull(TblContContador("Irpj"))) Then TxtIrpj = Trim(TblContContador("Irpj")) Else TxtIrpj = ""
    Else
        '****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_xtmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_xtmp AS" + Chr(13)
        SQL = SQL + " SELECT * FROM ContContador WHERE ROWNUM = 1"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE " + "T" + UsuarioCodigo + "_xtmp SET Empresa = " + MSqlStr(TxtEmpresa)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO ContContador SELECT * FROM " + "T" + UsuarioCodigo + "_xtmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_xtmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(TxtEmpresa)
        Set TblContContador = AbreTabela.SqlSELECT(SQL)
        If Not (IsNull(TblContContador("Crc"))) Then TxtCrc = Trim(TblContContador("Crc")) Else TxtCrc = ""
        If Not (IsNull(TblContContador("Resultado"))) Then TxtResultado = Trim(TblContContador("Resultado")) Else TxtResultado = ""
        If Not (IsNull(TblContContador("Csll"))) Then TxtCsll = Trim(TblContContador("Csll")) Else TxtCsll = ""
        If Not (IsNull(TblContContador("Irpj"))) Then TxtIrpj = Trim(TblContContador("Irpj")) Else TxtIrpj = ""
        '****************************************************************************************************************************
        Set ContContador = Nothing
        '****************************************************************************************************************************
    End If
    '********************************************************************************************************************************
    SQL = "SELECT * FROM ContSpedEcf WHERE Empresa = " + MSqlStr(TxtEmpresa)
    Set TblContSpedEcf = AbreTabela.SqlSELECT(SQL)
    If Not (TblContSpedEcf.EOF) Then
        If Not (IsNull(TblContSpedEcf("Ind_Aliq_Csll"))) Then TxtAliq_Csll = Trim(TblContSpedEcf("Ind_Aliq_Csll")) Else TxtAliq_Csll = ""
    Else
        '****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_xtmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_xtmp AS" + Chr(13)
        SQL = SQL + " SELECT * FROM ContSpedEcf WHERE ROWNUM = 1"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " UPDATE " + "T" + UsuarioCodigo + "_xtmp SET Empresa = " + MSqlStr(TxtEmpresa)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO ContSpedEcf SELECT * FROM " + "T" + UsuarioCodigo + "_xtmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_xtmp"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "SELECT * FROM ContSpedEcf WHERE Empresa = " + MSqlStr(TxtEmpresa)
        Set TblContSpedEcf = AbreTabela.SqlSELECT(SQL)
        If Not (IsNull(TblContSpedEcf("Ind_Aliq_Csll"))) Then TxtAliq_Csll = Trim(TblContSpedEcf("Ind_Aliq_Csll")) Else TxtAliq_Csll = ""
        '****************************************************************************************************************************
        Set TblContSpedEcf = Nothing
        '****************************************************************************************************************************
    End If

End Sub
Private Sub DispLblNavegacao()
    If TxtEmpresa <> "" Then
        LblNavegacao = TxtEmpresa + " " + TxtApuracao
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtEmpresa = "" Then Exit Sub
    Botao_Gravar
    ' If Opcao = "I" Or Opcao = "A" Then
    '    Gravar_Tabela
    ' End If
    'If Opcao = "I" Then
    '    Opcao = "A"
    '    Gravar.Caption = "&Alterar"
    'End If
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Apuracao": CpoTxt(NCpo) = TxtApuracao: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Adicional": CpoTxt(NCpo) = TxtAdicional: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Crc": CpoTxt(NCpo) = TxtCrc: CpoMas(NCpo) = "A11"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContLalurCfg WHERE Empresa = " + MSqlStr(TxtEmpresa)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO ContLalurCfg(" + Chr(13)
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
                    SQL = SQL + MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    SQL = SQL + MSqlStr(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    SQL = SQL + MSqlDat(MFormatDH(CpoTxt(A), CpoMas(A), False))
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContLalurCfg SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    CpoDad = MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoDad = MSqlStr(Trim(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    CpoDad = MSqlDat(MFormatDH(CpoTxt(A), CpoMas(A), False))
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
        SQL = SQL + Chr(13) + "WHERE Empresa = " + MSqlStr(TxtEmpresa)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção!"
        Screen.MousePointer = 0
        Exit Sub
    End If
    On Error GoTo 0
ExitSub:
    '****************************************************************************************************************************
    SQL = "UPDATE ContContador SET " + Chr(13)
    SQL = SQL + " Crc = " + MSqlStr(TxtCrc) + "," + Chr(13)
    SQL = SQL + " Resultado = " + MSqlStr(TxtResultado) + "," + Chr(13)
    SQL = SQL + " Csll = " + MSqlStr(TxtCsll) + "," + Chr(13)
    SQL = SQL + " Irpj = " + MSqlStr(TxtIrpj) + " " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE ContSpedEcf SET " + Chr(13)
    SQL = SQL + " Ind_Aliq_Csll = " + MSqlStr(TxtAliq_Csll) + " " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************


    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    If TxtEmpresa = "" Then Exit Sub
    FocoPoint = False
    TxtEmpresa = ""
    TxtApuracao = ""
    TxtAdicional = ""
    LblICDescricao = ""
    TxtCrc = ""
    TxtAliq_Csll = ""
    TxtResultado = ""
    TxtCsll = ""
    TxtIrpj = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtEmpresa.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
        End If
End Sub

Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    '****************************************************************************************************************************
    CmdOkEfetivar.Visible = False
    '****************************************************************************************************************************
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
        DoEvents
        TxtEmpresa.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
        DoEvents
        TxtEmpresa.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
        Exit Sub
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
        OptApuracao.Visible = True
        Navega.Visible = True
        DoEvents
        OptEmpresa.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContLalurCfg.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de ContLalurCfg"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadEmpresa.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
        Exit Sub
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
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Empresa <> TxtEmpresa Then
            SQL = "SELECT Empresa FROM CadContLalurCfg WHERE Empresa = " + MSqlStr(TxtEmpresa)
            Set TblContLalurCfg = AbreTabela.SqlSELECT(SQL)
            If Not (TblContLalurCfg.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtEmpresa.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    'OptEmpresa_Click
    'Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    '****************************************************************************************************************************
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
    Limpa_Campos
    'End If
    '****************************************************************************************************************************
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
    TblContLalurCfg.MoveFirst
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
    If TblContLalurCfg.BOF Then Exit Sub
    TblContLalurCfg.MovePrevious
    If TblContLalurCfg.BOF Then Exit Sub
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
    If TblContLalurCfg.EOF Then Exit Sub
    TblContLalurCfg.MoveNext
    If TblContLalurCfg.EOF Then Exit Sub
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
    TblContLalurCfg.MoveLast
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
    Navega.SelStart = TblContLalurCfg.AbsolutePosition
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
    TblContLalurCfg.MoveFirst
    TblContLalurCfg.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContLalurCfg"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Empresa FROM ContLalurCfg"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblContLalurCfg = AbreTabela.SqlSELECT(SQL)
    TblContLalurCfg.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptApuracao_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContLalurCfg"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Empresa FROM ContLalurCfg"
    SQ = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Apuracao"
    Set TblContLalurCfg = AbreTabela.SqlSELECT(SQL)
    TblContLalurCfg.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptApuracao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
    If Opcao = "" Then Exit Sub
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadEmpresa.Show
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtEmpresa = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtEmpresa = "" Then Exit Sub
    TxtEmpresa = MFormat(TxtEmpresa, "##")
    DispLblNavegacao
    SQL = "SELECT Empresa FROM ContLalurCfg WHERE Empresa = " + MSqlStr(TxtEmpresa)
    Set TblContLalurCfg = AbreTabela.SqlSELECT(SQL)
    If Not (TblContLalurCfg.EOF) Then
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
    LblICDescricao = "LALUR :(IR) Imposto de Renda       LACS:(CSLL) Contribuição Social Lucro Liquido"
End Sub
Private Sub TxtApuracao_GotFocus()
    If MVal(TxtApuracao) = 0 Then TxtAdicional = "20000,00"
    TxtApuracao.SelStart = 0
    TxtApuracao.SelLength = Len(TxtApuracao)
    TxtApuracao.BackColor = &H80000016
End Sub
Private Sub TxtApuracao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtApuracao_KeyPress(KeyAscii As Integer)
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
    If Not (KeyAscii = Asc("M") Or KeyAscii = Asc("T") Or KeyAscii = Asc("A")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtApuracao_LostFocus()
    TxtApuracao.BackColor = &H80000005
End Sub
Private Sub TxtAdicional_GotFocus()
    TxtAdicional.SelStart = 0
    TxtAdicional.SelLength = Len(TxtAdicional)
    TxtAdicional.BackColor = &H80000016
End Sub
Private Sub TxtAdicional_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAdicional_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAdicional_LostFocus()
    TxtAdicional.BackColor = &H80000005
    If Len(TxtAdicional) <> 0 Then
        TxtAdicional = MFormat(TxtAdicional, "999999999999#,##")
    End If
End Sub
'****************************************************************************************************************************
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
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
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
'****************************************************************************************************************************
Private Sub TxtAliq_Csll_GotFocus()
    TxtAliq_Csll.SelStart = 0
    TxtAliq_Csll.SelLength = Len(TxtAliq_Csll)
    TxtAliq_Csll.BackColor = &H80000016
End Sub
Private Sub TxtAliq_Csll_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliq_Csll_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("1") Or KeyAscii > Asc("3") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAliq_Csll_LostFocus()
    TxtAliq_Csll.BackColor = &H80000005
End Sub
'****************************************************************************************************************************
Private Sub TxtResultado_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtResultado.SelStart = 0
    TxtResultado.SelLength = Len(TxtResultado)
    TxtResultado.BackColor = &H80000016
End Sub
Private Sub TxtResultado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtResultado = ""
        FocoPoint = True
        Set Foco = Me.TxtResultado
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtResultado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtResultado_LostFocus()
    MensStatusBar ""
    If Len(TxtResultado) <> 0 Then
        If Len(TxtResultado) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtResultado, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtResultado = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtResultado: Mascara: TxtResultado = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
        If MVal(TxtResultado) < 999999 Then
           TxtResultado = Left(CStr(MVal(TxtResultado)) + "0000000000000", 13)
        End If
    End If
    SQL = "SELECT Descricao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtResultado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       MsgBox TblCons("Descricao"), vbExclamation, "Atenção"
    End If
    Set TblCons = Nothing
    TxtResultado.BackColor = &H80000005
End Sub
'****************************************************************************************************************************
Private Sub TxtCsll_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCsll.SelStart = 0
    TxtCsll.SelLength = Len(TxtCsll)
    TxtCsll.BackColor = &H80000016
End Sub
Private Sub TxtCsll_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCsll = ""
        FocoPoint = True
        Set Foco = Me.TxtCsll
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCsll_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCsll_LostFocus()
    MensStatusBar ""
    If Len(TxtCsll) <> 0 Then
        If Len(TxtCsll) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtCsll, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtCsll = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtCsll: Mascara: TxtCsll = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
        If MVal(TxtCsll) < 999999 Then
           TxtCsll = Left(CStr(MVal(TxtCsll)) + "0000000000000", 13)
        End If
    End If
    SQL = "SELECT Descricao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtCsll)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       MsgBox TblCons("Descricao"), vbExclamation, "Atenção"
    End If
    Set TblCons = Nothing
    TxtCsll.BackColor = &H80000005
End Sub
'****************************************************************************************************************************
Private Sub TxtIrpj_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtIrpj.SelStart = 0
    TxtIrpj.SelLength = Len(TxtIrpj)
    TxtIrpj.BackColor = &H80000016
End Sub
Private Sub TxtIrpj_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtIrpj = ""
        FocoPoint = True
        Set Foco = Me.TxtIrpj
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIrpj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtIrpj_LostFocus()
    MensStatusBar ""
    If Len(TxtIrpj) <> 0 Then
        If Len(TxtIrpj) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtIrpj, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtIrpj = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtIrpj: Mascara: TxtIrpj = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
        If MVal(TxtIrpj) < 999999 Then
           TxtIrpj = Left(CStr(MVal(TxtIrpj)) + "0000000000000", 13)
        End If
    End If
    SQL = "SELECT Descricao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(TxtIrpj)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       MsgBox TblCons("Descricao"), vbExclamation, "Atenção"
    End If
    Set TblCons = Nothing
    TxtIrpj.BackColor = &H80000005
End Sub
'****************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub


