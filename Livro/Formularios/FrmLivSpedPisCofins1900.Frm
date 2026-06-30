VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivSpedPisCofins1900 
   Caption         =   "Cadastro do Registro 1900-Lucro Presumido-Tributação Base"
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
   Icon            =   "FrmLivSpedPisCofins1900.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtCfop 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1950
         MaxLength       =   4
         TabIndex        =   22
         Top             =   3470
         Width           =   820
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1950
         MaxLength       =   10
         TabIndex        =   4
         Top             =   830
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4905
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   38
         Top             =   500
         Width           =   420
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1950
         MaxLength       =   10
         TabIndex        =   2
         Top             =   500
         Width           =   1200
      End
      Begin VB.TextBox TxtModelo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1950
         MaxLength       =   2
         TabIndex        =   6
         Top             =   1160
         Width           =   420
      End
      Begin VB.TextBox TxtSerie 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4905
         MaxLength       =   4
         TabIndex        =   8
         Top             =   1160
         Width           =   480
      End
      Begin VB.TextBox TxtSubSerie 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7800
         MaxLength       =   4
         TabIndex        =   10
         Top             =   1160
         Width           =   480
      End
      Begin VB.TextBox TxtTipoDoc 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1950
         MaxLength       =   2
         TabIndex        =   12
         Top             =   1820
         Width           =   420
      End
      Begin VB.TextBox TxtValorReceita 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1950
         MaxLength       =   16
         TabIndex        =   15
         Top             =   2480
         Width           =   1920
      End
      Begin VB.TextBox TxtQtdDocumentos 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7560
         MaxLength       =   6
         TabIndex        =   17
         Top             =   2480
         Width           =   720
      End
      Begin VB.TextBox TxtCst 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1950
         MaxLength       =   2
         TabIndex        =   19
         Top             =   3140
         Width           =   420
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   915
         Left            =   1950
         MaxLength       =   1024
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   25
         Top             =   3800
         Width           =   8000
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   26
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
         TabIndex        =   27
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofins1900.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   28
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofins1900.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   29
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
         TabIndex        =   30
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofins1900.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   31
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofins1900.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   32
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivSpedPisCofins1900.frx":2052
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   33
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   34
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10860
         Top             =   5460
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
         Left            =   60
         Top             =   5310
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
               Picture         =   "FrmLivSpedPisCofins1900.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1900.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1900.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1900.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1900.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1900.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1900.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1900.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1900.frx":46FC
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofins1900.frx":4A16
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   36
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivSpedPisCofins1900.frx":4D32
      End
      Begin VB.Label LblCfopDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2815
         TabIndex        =   23
         Top             =   3470
         Width           =   5895
      End
      Begin VB.Label LblCfop 
         AutoSize        =   -1  'True
         Caption         =   "&Cfop :"
         Height          =   210
         Left            =   210
         TabIndex        =   21
         Top             =   3470
         Width           =   435
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   210
         TabIndex        =   3
         Top             =   830
         Width           =   420
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   5340
         TabIndex        =   40
         Top             =   500
         Width           =   4425
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   3930
         TabIndex        =   39
         Top             =   500
         Width           =   720
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   210
         TabIndex        =   1
         Top             =   500
         Width           =   690
      End
      Begin VB.Label LblModelo 
         AutoSize        =   -1  'True
         Caption         =   "&Modelo :"
         Height          =   210
         Left            =   210
         TabIndex        =   5
         Top             =   1160
         Width           =   600
      End
      Begin VB.Label LblSerie 
         AutoSize        =   -1  'True
         Caption         =   "&Série :"
         Height          =   210
         Left            =   3930
         TabIndex        =   7
         Top             =   1160
         Width           =   465
      End
      Begin VB.Label LblSubSerie 
         AutoSize        =   -1  'True
         Caption         =   "&Sub Série :"
         Height          =   210
         Left            =   6630
         TabIndex        =   9
         Top             =   1160
         Width           =   795
      End
      Begin VB.Label LblTipoDoc 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Documento :"
         Height          =   210
         Left            =   210
         TabIndex        =   11
         Top             =   1820
         Width           =   1245
      End
      Begin VB.Label LblTipoDocDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2385
         TabIndex        =   13
         Top             =   1820
         Width           =   5895
      End
      Begin VB.Label LblValorReceita 
         AutoSize        =   -1  'True
         Caption         =   "&Valor da Receita :"
         Height          =   210
         Left            =   210
         TabIndex        =   14
         Top             =   2480
         Width           =   1290
      End
      Begin VB.Label LblQtdDocumentos 
         AutoSize        =   -1  'True
         Caption         =   "&Qtd de Documentos :"
         Height          =   210
         Left            =   5910
         TabIndex        =   16
         Top             =   2480
         Width           =   1515
      End
      Begin VB.Label LblCst 
         AutoSize        =   -1  'True
         Caption         =   "&Cst :"
         Height          =   210
         Left            =   210
         TabIndex        =   18
         Top             =   3140
         Width           =   330
      End
      Begin VB.Label LblCstDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2415
         TabIndex        =   20
         Top             =   3140
         Width           =   5895
      End
      Begin VB.Label LblObservacao 
         AutoSize        =   -1  'True
         Caption         =   "&Observação :"
         Height          =   210
         Left            =   210
         TabIndex        =   24
         Top             =   3800
         Width           =   990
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
         TabIndex        =   37
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   35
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
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importação dos Dados de Faturamento"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmLivSpedPisCofins1900"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivSpedPisCofins1900 As Recordset
Dim TblLivSpedPisCofins1900Aux As Recordset
Dim Registro As String
Private Sub Form_Load()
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
    TlbOpcoes.Buttons(8).Enabled = True
    TlbOpcoes.Buttons(10).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptRegistro.Visible = False
    OptEmpresa.Visible = False
    OptRegistro.Value = False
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
    TlbOpcoes.Buttons(8).Enabled = False
    TlbOpcoes.Buttons(10).Enabled = False
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
    TxtModelo.Enabled = True
    TxtSerie.Enabled = True
    TxtSubSerie.Enabled = True
    TxtTipoDoc.Enabled = True
    TxtValorReceita.Enabled = True
    TxtQtdDocumentos.Enabled = True
    TxtCst.Enabled = True
    TxtCfop.Enabled = True
    TxtObservacao.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtModelo.Enabled = False
    TxtSerie.Enabled = False
    TxtSubSerie.Enabled = False
    TxtTipoDoc.Enabled = False
    TxtValorReceita.Enabled = False
    TxtQtdDocumentos.Enabled = False
    TxtCst.Enabled = False
    TxtCfop.Enabled = False
    TxtObservacao.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivSpedPisCofins1900.EOF Or TblLivSpedPisCofins1900.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivSpedPisCofins1900 WHERE Registro = " + MSqlStr(TblLivSpedPisCofins1900("Registro"))
    Set TblLivSpedPisCofins1900Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivSpedPisCofins1900Aux("Registro"))) Then TxtRegistro = Trim(TblLivSpedPisCofins1900Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivSpedPisCofins1900Aux("Empresa"))) Then TxtEmpresa = Trim(TblLivSpedPisCofins1900Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivSpedPisCofins1900Aux("Data"))) Then TxtData = Trim(TblLivSpedPisCofins1900Aux("Data")) Else TxtData = ""
    If Not (IsNull(TblLivSpedPisCofins1900Aux("Modelo"))) Then TxtModelo = Trim(TblLivSpedPisCofins1900Aux("Modelo")) Else TxtModelo = ""
    If Not (IsNull(TblLivSpedPisCofins1900Aux("Serie"))) Then TxtSerie = Trim(TblLivSpedPisCofins1900Aux("Serie")) Else TxtSerie = ""
    If Not (IsNull(TblLivSpedPisCofins1900Aux("SubSerie"))) Then TxtSubSerie = Trim(TblLivSpedPisCofins1900Aux("SubSerie")) Else TxtSubSerie = ""
    If Not (IsNull(TblLivSpedPisCofins1900Aux("TipoDoc"))) Then TxtTipoDoc = Trim(TblLivSpedPisCofins1900Aux("TipoDoc")) Else TxtTipoDoc = ""
    If Not (IsNull(TblLivSpedPisCofins1900Aux("ValorReceita"))) Then TxtValorReceita = MFormat(TblLivSpedPisCofins1900Aux("ValorReceita"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofins1900Aux("QtdDocumentos"))) Then TxtQtdDocumentos = MFormat(TblLivSpedPisCofins1900Aux("QtdDocumentos"), "99999#")
    If Not (IsNull(TblLivSpedPisCofins1900Aux("Cst"))) Then TxtCst = Trim(TblLivSpedPisCofins1900Aux("Cst")) Else TxtCst = ""
    If Not (IsNull(TblLivSpedPisCofins1900Aux("Cfop"))) Then TxtCfop = Trim(TblLivSpedPisCofins1900Aux("Cfop")) Else TxtCfop = ""
    If Not (IsNull(TblLivSpedPisCofins1900Aux("Observacao"))) Then TxtObservacao = Trim(TblLivSpedPisCofins1900Aux("Observacao")) Else TxtObservacao = ""
    DescricaoEmpresa
    DescricaoModelo
    DescricaoTipoDoc
    DescricaoCst
    DescricaoCfop
    Registro = TxtRegistro
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + " " + TxtData
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Modelo": CpoTxt(NCpo) = TxtModelo: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = TxtSerie: CpoMas(NCpo) = "A4"
    NCpo = NCpo + 1: Cpo(NCpo) = "SubSerie": CpoTxt(NCpo) = TxtSubSerie: CpoMas(NCpo) = "A4"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoDoc": CpoTxt(NCpo) = TxtTipoDoc: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorReceita": CpoTxt(NCpo) = TxtValorReceita: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "QtdDocumentos": CpoTxt(NCpo) = TxtQtdDocumentos: CpoMas(NCpo) = "99999#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cst": CpoTxt(NCpo) = TxtCst: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = TxtCfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A1024"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivSpedPisCofins1900 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivSpedPisCofins1900(" + Chr(13)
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
        SQL = "UPDATE LivSpedPisCofins1900 SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Registro = " + MSqlStr(Registro)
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
    Arquivo.CommitTrans
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    If TxtRegistro = "" Then Exit Sub
    FocoPoint = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtModelo = ""
    TxtSerie = ""
    TxtSubSerie = ""
    TxtTipoDoc = ""
    TxtValorReceita = ""
    TxtQtdDocumentos = ""
    TxtCst = ""
    TxtCfop = ""
    TxtObservacao = ""
    LblEmpresaDescricao.Caption = ""
    LblTipoDocDescricao.Caption = ""
    LblCstDescricao.Caption = ""
    LblCfopDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    '************************************************************************************************************************
    'If TxtRegistro  = "" Then TxtRegistro.SetFocus : Exit Sub
    'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
    'If TxtData  = "" Then TxtData.SetFocus : Exit Sub
    'If TxtModelo  = "" Then TxtModelo.SetFocus : Exit Sub
    'If TxtSerie  = "" Then TxtSerie.SetFocus : Exit Sub
    'If TxtSubSerie  = "" Then TxtSubSerie.SetFocus : Exit Sub
    'If TxtTipoDoc  = "" Then TxtTipoDoc.SetFocus : Exit Sub
    'If TxtValorReceita  = "" Then TxtValorReceita.SetFocus : Exit Sub
    'If TxtQtdDocumentos  = "" Then TxtQtdDocumentos.SetFocus : Exit Sub
    'If TxtCst  = "" Then TxtCst.SetFocus : Exit Sub
    'If TxtCfop  = "" Then TxtCfop.SetFocus : Exit Sub
    'If TxtObservacao  = "" Then TxtObservacao.SetFocus : Exit Sub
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
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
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
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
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
        OptRegistro.Visible = True
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofins1900.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivSpedPisCofins1900"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivSpedPisCofins1900.Show
    End If
    If Button.Key = "CmdImportar" Then
        Importar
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
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM CadLivSpedPisCofins1900 WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivSpedPisCofins1900 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofins1900.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
                TxtRegistro.SetFocus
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
    'OptRegistro_Click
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
    TxtRegistro.SetFocus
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
    On Error Resume Next
    TblLivSpedPisCofins1900.MoveFirst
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
    If TblLivSpedPisCofins1900.BOF Then Exit Sub
    TblLivSpedPisCofins1900.MovePrevious
    If TblLivSpedPisCofins1900.BOF Then Exit Sub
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
    If TblLivSpedPisCofins1900.EOF Then Exit Sub
    TblLivSpedPisCofins1900.MoveNext
    If TblLivSpedPisCofins1900.EOF Then Exit Sub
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
    TblLivSpedPisCofins1900.MoveLast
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
    Navega.SelStart = TblLivSpedPisCofins1900.AbsolutePosition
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
    On Error Resume Next
    TblLivSpedPisCofins1900.MoveFirst
    TblLivSpedPisCofins1900.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivSpedPisCofins1900"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofins1900"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivSpedPisCofins1900 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofins1900.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivSpedPisCofins1900"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofins1900"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivSpedPisCofins1900 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofins1900.MoveFirst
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
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        If TxtRegistro = "" Then
            TxtRegistro = MFormat(MVal(PSqlMaxReg("LivSpedPisCofins1900", "Registro", TblWorkEmp("Empresa")) + 1), "##########")
            'TxtRegistro = PSqlRegSeq("LivSpedPisCofins1900",TblWorkEmp("Empresa"), True)
            'TxtRegistro = PSqlCodDisp("LivSpedPisCofins1900",10,TblWorkEmp("Empresa"))
            TxtRegistro.Locked = True
        End If
    Else
        TxtRegistro.Locked = False
    End If
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtRegistro
        FrmGridLivSpedPisCofins1900.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtRegistro = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        '   DescricaoRegistro
        '   DESREMARK QUANDO HOUVER GRID
        '   If Opcao = "A" Then
        '      CmdXXXXX(0).SetFocus '
        '      Exit Sub
        '   Else
        Sendkeys "{TAB}"
        Exit Sub
        '   End If
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtRegistro = "" Then Exit Sub
    TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(TxtRegistro, "##########"), 3)
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    DispLblNavegacao
    SQL = "SELECT Registro FROM LivSpedPisCofins1900 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivSpedPisCofins1900 = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofins1900.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
            Limpa_Campos
            TxtRegistro.SetFocus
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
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
        FrmGridEmpresa.Show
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        TxtEmpresa = MFormat(TxtEmpresa, "##")
        DescricaoEmpresa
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
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtEmpresa = ""
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtData_GotFocus()
    If TxtRegistro <> "" And (TxtData = "" Or Val(TxtData) = 0) Then
        TxtData = CStr(MDataUlt(TblWorkEmp("Data")))
    End If
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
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
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        TxtData = MFormat(TxtData, "##/##/####")
    End If
End Sub
Private Sub TxtModelo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtModelo.SelStart = 0
    TxtModelo.SelLength = Len(TxtModelo)
    TxtModelo.BackColor = &H80000016
End Sub
Private Sub TxtModelo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtModelo = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtModelo
        FrmGridCobDocTipo.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtModelo_KeyPress(KeyAscii As Integer)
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
End Sub
Private Sub TxtModelo_LostFocus()
    TxtModelo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtModelo) <> 0 Then
        DescricaoModelo
    End If
End Sub
Private Sub DescricaoModelo()
    If TxtModelo = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CobDocTipo WHERE Codigo = " + MSqlStr(TxtModelo) + " OR ModeloFiscal = " + MSqlStr(TxtModelo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblModeloDescricao.Caption = TblCons("Nome")
        TxtModelo = TblCons("Codigo")
    Else
        LblModeloDescricao.Caption = ""
        If TxtModelo <> "" Then
            MsgBox "Modelo Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtModelo = ""
            TxtModelo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtSerie_GotFocus()
    TxtSerie.SelStart = 0
    TxtSerie.SelLength = Len(TxtSerie)
    TxtSerie.BackColor = &H80000016
End Sub
Private Sub TxtSerie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSerie_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSerie_LostFocus()
    TxtSerie.BackColor = &H80000005
End Sub
Private Sub TxtSubserie_GotFocus()
    TxtSubSerie.SelStart = 0
    TxtSubSerie.SelLength = Len(TxtSubSerie)
    TxtSubSerie.BackColor = &H80000016
End Sub
Private Sub TxtSubserie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSubserie_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSubserie_LostFocus()
    TxtSubSerie.BackColor = &H80000005
End Sub
Private Sub TxtTipoDoc_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoDoc.SelStart = 0
    TxtTipoDoc.SelLength = Len(TxtTipoDoc)
    TxtTipoDoc.BackColor = &H80000016
End Sub
Private Sub TxtTipoDoc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
       Ms = "00-REGULAR" + Chr(13)
       Ms = Ms + "02-CANCELADO" + Chr(13)
       Ms = Ms + "99-OUTROS"
       MsgBox Ms, , "Tipo Documento"
       TxtTipoDoc = "00"
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoDoc_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoDoc_LostFocus()
    TxtTipoDoc.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoDoc) <> 0 Then
        TxtTipoDoc = MFormat(TxtTipoDoc, "##")
        DescricaoTipoDoc
    End If
End Sub
Private Sub DescricaoTipoDoc()
    If TxtTipoDoc = "" Then Exit Sub
    If Not (TxtTipoDoc = "00" Or TxtTipoDoc = "02" Or TxtTipoDoc = "99") Then
        LblTipoDocDescricao.Caption = ""
        TxtTipoDoc = ""
        MsgBox "TipoDoc Não Cadastrado", vbExclamation, "Atenção !!!"
        TxtTipoDoc.SetFocus
    Else
        If TxtTipoDoc = "00" Then LblTipoDocDescricao.Caption = "DOCUMENTO REGULAR"
        If TxtTipoDoc = "02" Then LblTipoDocDescricao.Caption = "DOCUMENTO CANCELADO"
        If TxtTipoDoc = "99" Then LblTipoDocDescricao.Caption = "OUTROS DOCUMENTOS"
    End If
End Sub
Private Sub TxtValorReceita_GotFocus()
    TxtValorReceita.SelStart = 0
    TxtValorReceita.SelLength = Len(TxtValorReceita)
    TxtValorReceita.BackColor = &H80000016
End Sub
Private Sub TxtValorReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorReceita_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValorReceita_LostFocus()
    TxtValorReceita.BackColor = &H80000005
    If Len(TxtValorReceita) <> 0 Then
        TxtValorReceita = MFormat(TxtValorReceita, "999999999999#,##")
    End If
End Sub
Private Sub TxtQtdDocumentos_GotFocus()
    TxtQtdDocumentos.SelStart = 0
    TxtQtdDocumentos.SelLength = Len(TxtQtdDocumentos)
    TxtQtdDocumentos.BackColor = &H80000016
End Sub
Private Sub TxtQtdDocumentos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQtdDocumentos_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQtdDocumentos_LostFocus()
    TxtQtdDocumentos.BackColor = &H80000005
    If Len(TxtQtdDocumentos) <> 0 Then
        TxtQtdDocumentos = MFormat(TxtQtdDocumentos, "99999#")
    End If
End Sub
Private Sub TxtCst_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCst.SelStart = 0
    TxtCst.SelLength = Len(TxtCst)
    TxtCst.BackColor = &H80000016
End Sub
Private Sub TxtCst_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCst = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCst
        FrmGridLivSTributariaPisCofins.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCst_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCst_LostFocus()
    TxtCst.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCst) <> 0 Then
        TxtCst = MFormat(TxtCst, "##")
        DescricaoCst
    End If
End Sub
Private Sub DescricaoCst()
    If TxtCst = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivSTributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCst)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCstDescricao.Caption = TblCons("Descricao")
        If TxtCst >= "50" Then
            MsgBox "Cst Inválido", vbExclamation, "Atenção !!!"
            TxtCst = ""
            TxtCst.SetFocus
        End If
    Else
        LblCstDescricao.Caption = ""
        If TxtCst <> "" Then
            MsgBox "Cst Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCst = ""
            TxtCst.SetFocus
        End If
    End If
    Set TblCons = Nothing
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
        FGrid = True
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfop_LostFocus()
    TxtCfop.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCfop) <> 0 Then
        TxtCfop = MFormat(TxtCfop, "####")
        DescricaoCfop
    End If
End Sub
Private Sub DescricaoCfop()
    If TxtCfop = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(TxtCfop)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCfopDescricao.Caption = TblCons("Nome")
    Else
        LblCfopDescricao.Caption = ""
        If TxtCfop <> "" Then
            MsgBox "Cfop Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCfop = ""
            TxtCfop.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub Importar()
    Desativa_Botao
    Me.Hide
    Msg = MsgBox("Excluir Movimentos Existentes" + Chr(13) + "e Importar Faturamento do Mes ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção ...  ")
    Me.Show: DoEvents
    If Msg = vbNo Then
       Ativa_Botao
       Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '-----------------------------------------------------------------------------------------------------------------------------------------------------
    SQL = " DELETE LivSpedPisCofins1900" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
    AbreTabela.SqlSELECT (SQL)
    '-----------------------------------------------------------------------------------------------------------------------------------------------------
    SQL = " SELECT Modelofiscal,Serie,Cst,Cfop,Sum(total) AS Total,Count(Registro) AS Quantidade" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "          SELECT 'MR' AS ModeloFiscal,'D' AS Serie,I.CstPis AS Cst,I.Cfop AS Cfop,SUM(I.Total) AS Total,V.Registro" + Chr(13)
    SQL = SQL + "          FROM VendaEcf V,VendaEcfCupomItem I" + Chr(13)
    SQL = SQL + "          WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "          AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "          AND   V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "          GROUP BY I.CstPis,I.Cfop,V.Registro " + Chr(13)
    SQL = SQL + "          UNION " + Chr(13)
    SQL = SQL + "          SELECT 'MR' AS ModeloFiscal,'D' AS Serie,'00' AS Cst,'0000' AS Cfop,SUM(I.Cancelados) AS Total,V.Registro" + Chr(13)
    SQL = SQL + "          FROM VendaEcf V,VendaEcfCupomItem I" + Chr(13)
    SQL = SQL + "          WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "          AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "          AND   V.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "          GROUP BY V.Registro " + Chr(13)
    SQL = SQL + "          UNION " + Chr(13)
    SQL = SQL + "          SELECT DECODE(V.ChaveNfe,NULL,'NF','FE') AS ModeloFiscal,V.Serie,I.CstPis AS Cst,I.Cfop AS Cfop,SUM(I.Total) AS Total,V.Registro" + Chr(13)
    SQL = SQL + "          FROM VendaPedido V,VendaPedidoItem I" + Chr(13)
    SQL = SQL + "          WHERE V.Registro = I.Registro" + Chr(13)
    SQL = SQL + "          AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "          AND   V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "          AND   V.EntSai = 'S'" + Chr(13)
    SQL = SQL + "          AND   I.Cfop IN('5101','5102','5103','5104','5107','5108','5111','5116','5118','5120','5405','5655','5656','6101','6102','6103','6107','6120','6405','6655','6656')" + Chr(13)
    SQL = SQL + "          GROUP BY DECODE(V.ChaveNfe,NULL,'NF','FE'),V.Serie,I.CstPis,I.Cfop,V.Registro " + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + " GROUP BY ModeloFiscal,Serie,Cst,Cfop" + Chr(13)
    SQL = SQL + " ORDER BY ModeloFiscal,Serie,Cst,Cfop"
    Set TblConsImport = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsImport.EOF) Then
       TblConsImport.MoveFirst
       While Not (TblConsImport.EOF)
            Registro = MFormat(MVal(PSqlMaxReg("LivSpedPisCofins1900", "Registro", TblWorkEmp("Empresa")) + 1), "##########")
            SQL = " INSERT INTO LivSpedPisCofins1900(" + Chr(13)
            SQL = SQL + " Registro , " + Chr(13)
            SQL = SQL + " Empresa , " + Chr(13)
            SQL = SQL + " Data , " + Chr(13)
            SQL = SQL + " Modelo , " + Chr(13)
            SQL = SQL + " Serie , " + Chr(13)
            SQL = SQL + " SubSerie , " + Chr(13)
            SQL = SQL + " TipoDoc , " + Chr(13)
            SQL = SQL + " ValorReceita , " + Chr(13)
            SQL = SQL + " QtdDocumentos , " + Chr(13)
            SQL = SQL + " Cst , " + Chr(13)
            SQL = SQL + " Cfop , " + Chr(13)
            SQL = SQL + " Observacao )" + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(Registro) + ", " + Chr(13)                                                                                               'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                                  'Empresa
            SQL = SQL + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + ", " + Chr(13)                                                                           'Data
            SQL = SQL + MSqlStr(TblConsImport("ModeloFiscal")) + ", " + Chr(13)                                                                          'Modelo
            SQL = SQL + MSqlStr(TblConsImport("Serie")) + ", " + Chr(13)                                                                                 'Serie
            SQL = SQL + " NULL , " + Chr(13)                                                                                                             'SubSerie
            SQL = SQL + " '00' , " + Chr(13)                                                                                                             'TipoDoc
            SQL = SQL + MSqlNum(TblConsImport("Total")) + ", " + Chr(13)                                                                                 'ValorReceita
            SQL = SQL + MSqlNum(TblConsImport("Quantidade")) + ", " + Chr(13)                                                                            'Quantidade
            SQL = SQL + MSqlStr(TblConsImport("Cst")) + ", " + Chr(13)                                                                                   'Cst
            SQL = SQL + MSqlStr(TblConsImport("Cfop")) + ", " + Chr(13)                                                                                  'Cfop
            SQL = SQL + " 'IMPORTADO DO FATURAMENTO' )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '-----------------------------------------------------------------------------------------------------------------------------------------------------
            SQL = "SELECT Registro FROM LivSpedPisCofins1900 WHERE Registro = " + MSqlStr(Registro)
            Set TblLivSpedPisCofins1900 = AbreTabela.SqlSELECT(SQL)
            Ler_Tabela
            DoEvents
            '-----------------------------------------------------------------------------------------------------------------------------------------------------
            TblConsImport.MoveNext
       Wend
    End If
    Set TblConsImport = Nothing
    Screen.MousePointer = 0
    Limpa_Campos
    Ativa_Botao
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
