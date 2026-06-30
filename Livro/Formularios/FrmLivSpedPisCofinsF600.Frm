VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivSpedPisCofinsF600 
   Caption         =   "Cadastro do Registro F600-Contribuição Retida na Fonte"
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
   Icon            =   "FrmLivSpedPisCofinsF600.frx":0000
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
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2010
         MaxLength       =   10
         TabIndex        =   2
         Top             =   360
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2010
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   4
         Top             =   720
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2010
         MaxLength       =   10
         TabIndex        =   7
         Top             =   1080
         Width           =   1200
      End
      Begin VB.TextBox TxtIndNatRet 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2010
         MaxLength       =   2
         TabIndex        =   9
         ToolTipText     =   "01-Orgãos 02-Entidades 03-Privado 04-Cooperativas 05-Maquinas 99-Outras"
         Top             =   1440
         Width           =   420
      End
      Begin VB.TextBox TxtVlrBaseRet 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2010
         MaxLength       =   18
         TabIndex        =   11
         Top             =   1800
         Width           =   2160
      End
      Begin VB.TextBox TxtVlrRet 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2010
         MaxLength       =   16
         TabIndex        =   13
         Top             =   2160
         Width           =   1920
      End
      Begin VB.TextBox TxtCodReceita 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2010
         MaxLength       =   4
         TabIndex        =   15
         Top             =   2520
         Width           =   480
      End
      Begin VB.TextBox TxtIndNatRec 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2010
         MaxLength       =   1
         TabIndex        =   17
         ToolTipText     =   "0-Não cumulativa 1-Cumulativa"
         Top             =   2880
         Width           =   250
      End
      Begin VB.TextBox TxtCnpj 
         Height          =   315
         Left            =   2010
         MaxLength       =   14
         TabIndex        =   19
         Top             =   3240
         Width           =   1680
      End
      Begin VB.TextBox TxtVlrReTPis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2010
         MaxLength       =   16
         TabIndex        =   21
         Top             =   3600
         Width           =   1920
      End
      Begin VB.TextBox TxtVlrRetCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2010
         MaxLength       =   16
         TabIndex        =   23
         Top             =   3960
         Width           =   1920
      End
      Begin VB.TextBox TxtIndDec 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1995
         MaxLength       =   1
         TabIndex        =   25
         Top             =   4290
         Width           =   250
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
         Picture         =   "FrmLivSpedPisCofinsF600.frx":030A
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
         Picture         =   "FrmLivSpedPisCofinsF600.frx":0A5C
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
         Picture         =   "FrmLivSpedPisCofinsF600.frx":11AE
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
         Picture         =   "FrmLivSpedPisCofinsF600.frx":1900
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
         Picture         =   "FrmLivSpedPisCofinsF600.frx":2052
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
         Left            =   90
         Top             =   5460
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
         Left            =   10710
         Top             =   5370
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
               Picture         =   "FrmLivSpedPisCofinsF600.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF600.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF600.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF600.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF600.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF600.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF600.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF600.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF600.frx":46FC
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
         Picture         =   "FrmLivSpedPisCofinsF600.frx":4A16
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   180
         TabIndex        =   1
         Top             =   360
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   180
         TabIndex        =   3
         Top             =   720
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2475
         TabIndex        =   5
         Top             =   720
         Width           =   5895
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   180
         TabIndex        =   6
         Top             =   1080
         Width           =   420
      End
      Begin VB.Label LblIndNatRet 
         AutoSize        =   -1  'True
         Caption         =   "&Ind.Nat.Ret :"
         Height          =   210
         Left            =   180
         TabIndex        =   8
         Top             =   1440
         Width           =   870
      End
      Begin VB.Label LblVlrBaseRet 
         AutoSize        =   -1  'True
         Caption         =   "&Vlr.Base Ret :"
         Height          =   210
         Left            =   180
         TabIndex        =   10
         Top             =   1800
         Width           =   1005
      End
      Begin VB.Label LblVlrRet 
         AutoSize        =   -1  'True
         Caption         =   "&Vlr.Ret :"
         Height          =   210
         Left            =   180
         TabIndex        =   12
         Top             =   2160
         Width           =   585
      End
      Begin VB.Label LblCodReceita 
         AutoSize        =   -1  'True
         Caption         =   "&Cod.Receita :"
         Height          =   210
         Left            =   180
         TabIndex        =   14
         Top             =   2520
         Width           =   960
      End
      Begin VB.Label LblIndNatRec 
         AutoSize        =   -1  'True
         Caption         =   "&Ind.Nat.Rec :"
         Height          =   210
         Left            =   180
         TabIndex        =   16
         Top             =   2880
         Width           =   915
      End
      Begin VB.Label LblCnpj 
         AutoSize        =   -1  'True
         Caption         =   "&Cnpj :"
         Height          =   210
         Left            =   180
         TabIndex        =   18
         Top             =   3240
         Width           =   405
      End
      Begin VB.Label LblVlrReTPis 
         AutoSize        =   -1  'True
         Caption         =   "&Vlr.Ret. Pis :"
         Height          =   210
         Left            =   180
         TabIndex        =   20
         Top             =   3600
         Width           =   885
      End
      Begin VB.Label LblVlrRetCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Vlr.Ret.Cofins :"
         Height          =   210
         Left            =   180
         TabIndex        =   22
         Top             =   3960
         Width           =   1095
      End
      Begin VB.Label LblIndDec 
         AutoSize        =   -1  'True
         Caption         =   "&Ind.Dec :"
         Height          =   210
         Left            =   195
         TabIndex        =   24
         Top             =   4290
         Width           =   630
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
Attribute VB_Name = "FrmLivSpedPisCofinsF600"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivSpedPisCofinsF600 As Recordset
Dim TblLivSpedPisCofinsF600Aux As Recordset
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
    TlbOpcoes.Buttons(9).Enabled = False
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
    TxtIndNatRet.Enabled = True
    TxtVlrBaseRet.Enabled = True
    TxtVlrRet.Enabled = True
    TxtCodReceita.Enabled = True
    TxtIndNatRec.Enabled = True
    TxtCnpj.Enabled = True
    TxtVlrReTPis.Enabled = True
    TxtVlrRetCofins.Enabled = True
    TxtIndDec.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtIndNatRet.Enabled = False
    TxtVlrBaseRet.Enabled = False
    TxtVlrRet.Enabled = False
    TxtCodReceita.Enabled = False
    TxtIndNatRec.Enabled = False
    TxtCnpj.Enabled = False
    TxtVlrReTPis.Enabled = False
    TxtVlrRetCofins.Enabled = False
    TxtIndDec.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivSpedPisCofinsF600.EOF Or TblLivSpedPisCofinsF600.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivSpedPisCofinsF600 WHERE Registro = " + MSqlStr(TblLivSpedPisCofinsF600("Registro"))
    Set TblLivSpedPisCofinsF600Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("Registro"))) Then TxtRegistro = Trim(TblLivSpedPisCofinsF600Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("Empresa"))) Then TxtEmpresa = Trim(TblLivSpedPisCofinsF600Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("Data"))) Then TxtData = Trim(TblLivSpedPisCofinsF600Aux("Data")) Else TxtData = ""
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("IndNatRet"))) Then TxtIndNatRet = Trim(TblLivSpedPisCofinsF600Aux("IndNatRet")) Else TxtIndNatRet = ""
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("VlrBaseRet"))) Then TxtVlrBaseRet = MFormat(TblLivSpedPisCofinsF600Aux("VlrBaseRet"), "999999999999#,####")
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("VlrRet"))) Then TxtVlrRet = MFormat(TblLivSpedPisCofinsF600Aux("VlrRet"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("CodReceita"))) Then TxtCodReceita = Trim(TblLivSpedPisCofinsF600Aux("CodReceita")) Else TxtCodReceita = ""
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("IndNatRec"))) Then TxtIndNatRec = Trim(TblLivSpedPisCofinsF600Aux("IndNatRec")) Else TxtIndNatRec = ""
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("Cnpj"))) Then TxtCnpj = Trim(TblLivSpedPisCofinsF600Aux("Cnpj")) Else TxtCnpj = ""
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("VlrReTPis"))) Then TxtVlrReTPis = MFormat(TblLivSpedPisCofinsF600Aux("VlrReTPis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("VlrRetCofins"))) Then TxtVlrRetCofins = MFormat(TblLivSpedPisCofinsF600Aux("VlrRetCofins"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF600Aux("IndDec"))) Then TxtIndDec = Trim(TblLivSpedPisCofinsF600Aux("IndDec")) Else TxtIndDec = ""
    DescricaoEmpresa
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
    NCpo = NCpo + 1: Cpo(NCpo) = "IndNatRet": CpoTxt(NCpo) = TxtIndNatRet: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrBaseRet": CpoTxt(NCpo) = TxtVlrBaseRet: CpoMas(NCpo) = "999999999999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrRet": CpoTxt(NCpo) = TxtVlrRet: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CodReceita": CpoTxt(NCpo) = TxtCodReceita: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndNatRec": CpoTxt(NCpo) = TxtIndNatRec: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cnpj": CpoTxt(NCpo) = TxtCnpj: CpoMas(NCpo) = "##############"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrReTPis": CpoTxt(NCpo) = TxtVlrReTPis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlrRetCofins": CpoTxt(NCpo) = TxtVlrRetCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndDec": CpoTxt(NCpo) = TxtIndDec: CpoMas(NCpo) = "A1"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivSpedPisCofinsF600 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivSpedPisCofinsF600(" + Chr(13)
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
        SQL = "UPDATE LivSpedPisCofinsF600 SET " + Chr(13)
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
    TxtIndNatRet = ""
    TxtVlrBaseRet = ""
    TxtVlrRet = ""
    TxtCodReceita = ""
    TxtIndNatRec = ""
    TxtCnpj = ""
    TxtVlrReTPis = ""
    TxtVlrRetCofins = ""
    TxtIndDec = ""
    LblEmpresaDescricao.Caption = ""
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
        'If TxtIndNatRet  = "" Then TxtIndNatRet.SetFocus : Exit Sub
        'If TxtVlrBaseRet  = "" Then TxtVlrBaseRet.SetFocus : Exit Sub
        'If TxtVlrRet  = "" Then TxtVlrRet.SetFocus : Exit Sub
        'If TxtCodReceita  = "" Then TxtCodReceita.SetFocus : Exit Sub
        'If TxtIndNatRec  = "" Then TxtIndNatRec.SetFocus : Exit Sub
        'If TxtCnpj  = "" Then TxtCnpj.SetFocus : Exit Sub
        'If TxtVlrReTPis  = "" Then TxtVlrReTPis.SetFocus : Exit Sub
        'If TxtVlrRetCofins  = "" Then TxtVlrRetCofins.SetFocus : Exit Sub
        'If TxtIndDec  = "" Then TxtIndDec.SetFocus : Exit Sub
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
        Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofinsF600.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de LivSpedPisCofinsF600"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivSpedPisCofinsF600.Show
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
            SQL = "SELECT Registro FROM CadLivSpedPisCofinsF600 WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivSpedPisCofinsF600 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofinsF600.EOF) Then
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
    TblLivSpedPisCofinsF600.MoveFirst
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
    If TblLivSpedPisCofinsF600.BOF Then Exit Sub
    TblLivSpedPisCofinsF600.MovePrevious
    If TblLivSpedPisCofinsF600.BOF Then Exit Sub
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
    If TblLivSpedPisCofinsF600.EOF Then Exit Sub
    TblLivSpedPisCofinsF600.MoveNext
    If TblLivSpedPisCofinsF600.EOF Then Exit Sub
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
    TblLivSpedPisCofinsF600.MoveLast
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
    Navega.SelStart = TblLivSpedPisCofinsF600.AbsolutePosition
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
    TblLivSpedPisCofinsF600.MoveFirst
    TblLivSpedPisCofinsF600.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivSpedPisCofinsF600"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofinsF600"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivSpedPisCofinsF600 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF600.MoveFirst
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
    SQL = "SELECT Count(*) FROM LivSpedPisCofinsF600"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofinsF600"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivSpedPisCofinsF600 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF600.MoveFirst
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
        SQL = "SELECT MAX(Registro) FROM LivSpedPisCofinsF600 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblConsReg = AbreTabela.SqlSELECT(SQL)
        TxtRegistro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
        Set TblConsReg = Nothing
        TxtRegistro = TblWorkEmp("Empresa") + Mid(TxtRegistro, 3)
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
        FrmGridLivSpedPisCofinsF600.Show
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
        Sendkeys "{TAB}"
        Exit Sub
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
    TxtRegistro = MFormat(TxtRegistro, "##########")
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtRegistro = TblWorkEmp("Empresa") + Mid(TxtRegistro, 3)
    DispLblNavegacao
    SQL = "SELECT Registro FROM LivSpedPisCofinsF600 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivSpedPisCofinsF600 = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofinsF600.EOF) Then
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
        TxtData = CStr(TblWorkEmp("Data"))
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
Private Sub TxtIndNatRet_GotFocus()
    TxtIndNatRet.SelStart = 0
    TxtIndNatRet.SelLength = Len(TxtIndNatRet)
    TxtIndNatRet.BackColor = &H80000016
End Sub
Private Sub TxtIndNatRet_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIndNatRet_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIndNatRet_LostFocus()
    TxtIndNatRet.BackColor = &H80000005
    If Len(TxtIndNatRet) <> 0 Then
        TxtIndNatRet = MFormat(TxtIndNatRet, "##")
        If Not (TxtIndNatRet = "01" Or TxtIndNatRet = "02" Or TxtIndNatRet = "03" Or TxtIndNatRet = "04" Or TxtIndNatRet = "05" Or TxtIndNatRet = "99") Then
            TxtIndNatRet.SetFocus
        End If
    End If
End Sub
Private Sub TxtVlrBaseRet_GotFocus()
    TxtVlrBaseRet.SelStart = 0
    TxtVlrBaseRet.SelLength = Len(TxtVlrBaseRet)
    TxtVlrBaseRet.BackColor = &H80000016
End Sub
Private Sub TxtVlrBaseRet_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrBaseRet_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrBaseRet_LostFocus()
    TxtVlrBaseRet.BackColor = &H80000005
    If Len(TxtVlrBaseRet) <> 0 Then
        TxtVlrBaseRet = MFormat(TxtVlrBaseRet, "999999999999#,####")
    End If
End Sub
Private Sub TxtVlrRet_GotFocus()
    TxtVlrRet.SelStart = 0
    TxtVlrRet.SelLength = Len(TxtVlrRet)
    TxtVlrRet.BackColor = &H80000016
End Sub
Private Sub TxtVlrRet_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrRet_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrRet_LostFocus()
    TxtVlrRet.BackColor = &H80000005
    If Len(TxtVlrRet) <> 0 Then
        TxtVlrRet = MFormat(TxtVlrRet, "999999999999#,##")
    End If
End Sub
Private Sub TxtCodReceita_GotFocus()
    TxtCodReceita.SelStart = 0
    TxtCodReceita.SelLength = Len(TxtCodReceita)
    TxtCodReceita.BackColor = &H80000016
End Sub
Private Sub TxtCodReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodReceita_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCodReceita_LostFocus()
    TxtCodReceita.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCodReceita) <> 0 Then
        TxtCodReceita = MFormat(TxtCodReceita, "####")
    End If
End Sub
Private Sub TxtIndNatRec_GotFocus()
    TxtIndNatRec.SelStart = 0
    TxtIndNatRec.SelLength = Len(TxtIndNatRec)
    TxtIndNatRec.BackColor = &H80000016
End Sub
Private Sub TxtIndNatRec_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIndNatRec_KeyPress(KeyAscii As Integer)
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
    If Not (KeyAscii = Asc("0") Or KeyAscii = Asc("1")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIndNatRec_LostFocus()
    TxtIndNatRec.BackColor = &H80000005
End Sub
Private Sub TxtCnpj_GotFocus()
    TxtCnpj.SelStart = 0
    TxtCnpj.SelLength = Len(TxtCnpj)
    TxtCnpj.BackColor = &H80000016
End Sub
Private Sub TxtCnpj_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpj_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCnpj_LostFocus()
    TxtCnpj.BackColor = &H80000005
    If Len(TxtCnpj) <> 0 Then
        TxtCnpj = MFormat(TxtCnpj, "##############")
    End If
End Sub
Private Sub TxtVlrReTPis_GotFocus()
    TxtVlrReTPis.SelStart = 0
    TxtVlrReTPis.SelLength = Len(TxtVlrReTPis)
    TxtVlrReTPis.BackColor = &H80000016
End Sub
Private Sub TxtVlrReTPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrReTPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrReTPis_LostFocus()
    TxtVlrReTPis.BackColor = &H80000005
    If Len(TxtVlrReTPis) <> 0 Then
        TxtVlrReTPis = MFormat(TxtVlrReTPis, "999999999999#,##")
    End If
End Sub
Private Sub TxtVlrRetCofins_GotFocus()
    TxtVlrRetCofins.SelStart = 0
    TxtVlrRetCofins.SelLength = Len(TxtVlrRetCofins)
    TxtVlrRetCofins.BackColor = &H80000016
End Sub
Private Sub TxtVlrRetCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlrRetCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlrRetCofins_LostFocus()
    TxtVlrRetCofins.BackColor = &H80000005
    If Len(TxtVlrRetCofins) <> 0 Then
        TxtVlrRetCofins = MFormat(TxtVlrRetCofins, "999999999999#,##")
    End If
End Sub
Private Sub TxtIndDec_GotFocus()
    TxtIndDec.SelStart = 0
    TxtIndDec.SelLength = Len(TxtIndDec)
    TxtIndDec.BackColor = &H80000016
End Sub
Private Sub TxtIndDec_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIndDec_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIndDec_LostFocus()
    TxtIndDec.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
