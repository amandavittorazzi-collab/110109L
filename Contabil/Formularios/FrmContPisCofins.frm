VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContPisCofins 
   Caption         =   "Cadastro de Vinculos de Pis e Cofins x Contabilidade"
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
   Icon            =   "FrmContPisCofins.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   90
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtTpSSt 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   22
         Top             =   4100
         Width           =   600
      End
      Begin VB.TextBox TxtTpSTributado 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   16
         Top             =   3400
         Width           =   600
      End
      Begin VB.TextBox TxtTpSIsento 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   19
         Top             =   3750
         Width           =   600
      End
      Begin VB.TextBox TxtTpEIsento 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   9
         Top             =   1650
         Width           =   600
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   2
         Top             =   400
         Width           =   420
      End
      Begin VB.TextBox TxtTpETributado 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   6
         Top             =   1300
         Width           =   600
      End
      Begin VB.TextBox TxtTpESt 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   12
         Top             =   2000
         Width           =   600
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   24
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
         TabIndex        =   25
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContPisCofins.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   26
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContPisCofins.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   27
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
         TabIndex        =   28
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContPisCofins.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   29
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContPisCofins.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   30
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContPisCofins.frx":2612
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   195
         Left            =   7360
         TabIndex        =   31
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10830
         Top             =   5490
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
            NumListImages   =   9
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPisCofins.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPisCofins.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPisCofins.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPisCofins.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPisCofins.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPisCofins.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPisCofins.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPisCofins.frx":49A0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPisCofins.frx":4CBC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   $"FrmContPisCofins.frx":4FD6
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   525
         Left            =   180
         TabIndex        =   33
         Top             =   4470
         Width           =   10965
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "TIPO DE MOVIMENTOS DE SAÍDAS BASE ICMS"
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
         Height          =   315
         Left            =   1450
         TabIndex        =   14
         Top             =   3050
         Width           =   6750
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H00FF0000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "TIPO DE MOVIMENTOS DE ENTRADAS BASE ICMS"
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
         Height          =   315
         Left            =   1450
         TabIndex        =   4
         Top             =   950
         Width           =   6750
      End
      Begin VB.Label LblTpSStDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2050
         TabIndex        =   23
         Top             =   4100
         Width           =   6120
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "&Subst.Tribut. :"
         Height          =   210
         Left            =   255
         TabIndex        =   21
         Top             =   4095
         Width           =   1005
      End
      Begin VB.Label LblTpSTributadoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2050
         TabIndex        =   17
         Top             =   3400
         Width           =   6120
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "&Tributado "
         Height          =   210
         Left            =   255
         TabIndex        =   15
         Top             =   3405
         Width           =   720
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Isento :"
         Height          =   210
         Left            =   255
         TabIndex        =   18
         Top             =   3750
         Width           =   525
      End
      Begin VB.Label LblTpSIsentoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2050
         TabIndex        =   20
         Top             =   3750
         Width           =   6120
      End
      Begin VB.Label LblTpEIsentoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2050
         TabIndex        =   10
         Top             =   1650
         Width           =   6120
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Isento :"
         Height          =   210
         Left            =   255
         TabIndex        =   8
         Top             =   1650
         Width           =   525
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   315
         Left            =   250
         TabIndex        =   1
         Top             =   400
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1890
         TabIndex        =   3
         Top             =   400
         Width           =   6330
      End
      Begin VB.Label LblDebiteCorr 
         AutoSize        =   -1  'True
         Caption         =   "&Tributado :"
         Height          =   210
         Left            =   255
         TabIndex        =   5
         Top             =   1305
         Width           =   765
      End
      Begin VB.Label LblTpETributadoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2050
         TabIndex        =   7
         Top             =   1300
         Width           =   6120
      End
      Begin VB.Label LblCredite 
         AutoSize        =   -1  'True
         Caption         =   "&Subst.Tribut. :"
         Height          =   210
         Left            =   255
         TabIndex        =   11
         Top             =   1995
         Width           =   1005
      End
      Begin VB.Label LblTpEStDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2050
         TabIndex        =   13
         Top             =   2000
         Width           =   6120
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   32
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
Attribute VB_Name = "FrmContPisCofins"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblContPisCofins As Recordset
Dim TblContPisCofinsAux As Recordset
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
    OptEmpresa.Visible = False
    OptEmpresa.Value = False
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
    TxtTpETributado.Enabled = True
    TxtTpEIsento.Enabled = True
    TxtTpESt.Enabled = True
    TxtTpSTributado.Enabled = True
    TxtTpSIsento.Enabled = True
    TxtTpSSt.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEmpresa.Enabled = False
    TxtTpETributado.Enabled = False
    TxtTpEIsento.Enabled = False
    TxtTpESt.Enabled = False
    TxtTpSTributado.Enabled = False
    TxtTpSIsento.Enabled = False
    TxtTpSSt.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM ContPisCofins WHERE Empresa = " + AspTip + TblContPisCofins("Empresa") + AspTip
    Set TblContPisCofinsAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContPisCofinsAux("Empresa"))) Then TxtEmpresa = Trim(TblContPisCofinsAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContPisCofinsAux("TpETributado"))) Then TxtTpETributado = Trim(TblContPisCofinsAux("TpETributado")) Else TxtTpETributado = ""
    If Not (IsNull(TblContPisCofinsAux("TpEIsento"))) Then TxtTpEIsento = Trim(TblContPisCofinsAux("TpEIsento")) Else TxtTpEIsento = ""
    If Not (IsNull(TblContPisCofinsAux("TpESt"))) Then TxtTpESt = Trim(TblContPisCofinsAux("TpESt")) Else TxtTpESt = ""
    If Not (IsNull(TblContPisCofinsAux("TpSTributado"))) Then TxtTpSTributado = Trim(TblContPisCofinsAux("TpSTributado")) Else TxtTpSTributado = ""
    If Not (IsNull(TblContPisCofinsAux("TpSIsento"))) Then TxtTpSIsento = Trim(TblContPisCofinsAux("TpSIsento")) Else TxtTpSIsento = ""
    If Not (IsNull(TblContPisCofinsAux("TpSSt"))) Then TxtTpSSt = Trim(TblContPisCofinsAux("TpSSt")) Else TxtTpSSt = ""
    DescricaoEmpresa
    DescricaoEmpresa
    DescricaoTpETributado
    DescricaoTpEIsento
    DescricaoTpESt
    DescricaoTpSTributado
    DescricaoTpSIsento
    DescricaoTpSSt
    Empresa = TxtEmpresa
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "TpETributado": CpoTxt(NCpo) = TxtTpETributado: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "TpEIsento": CpoTxt(NCpo) = TxtTpEIsento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "TpESt": CpoTxt(NCpo) = TxtTpESt: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "TpSTributado": CpoTxt(NCpo) = TxtTpSTributado: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "TpSIsento": CpoTxt(NCpo) = TxtTpSIsento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "TpSSt": CpoTxt(NCpo) = TxtTpSSt: CpoMas(NCpo) = "###"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContPisCofins WHERE Empresa=" + MSqlStr(TxtEmpresa)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        SQL = "SELECT Max(Empresa) FROM ContPisCofins"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxEmpresa = 0
        If Not (TblCons.EOF) Then MaxEmpresa = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM ContPisCofins WHERE Empresa = " + MSqlStr(TxtEmpresa)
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
        SQL = "INSERT INTO ContPisCofins(" + Chr(13)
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
                    CpoDad = AspTip + CpoTxt(A) + AspTip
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
        SQL = "UPDATE ContPisCofins SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(MascRet)
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + Trim(CpoTxt(A)) + AspTip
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
        SQL = SQL + Chr(13) + "WHERE Empresa=" + AspTip + Empresa + AspTip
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
    TxtEmpresa = ""
    LblEmpresaDescricao.Caption = ""
    TxtTpETributado = ""
    LblTpETributadoDescricao.Caption = ""
    TxtTpEIsento = ""
    LblTpEIsentoDescricao.Caption = ""
    TxtTpESt = ""
    LblTpEStDescricao.Caption = ""
    TxtTpSTributado = ""
    LblTpSTributadoDescricao.Caption = ""
    TxtTpSIsento = ""
    LblTpSIsentoDescricao.Caption = ""
    TxtTpSSt = ""
    LblTpSStDescricao.Caption = ""
    FocoPoint = False
    TxtEmpresa.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
        If TxtTpETributado = "" Then TxtTpETributado.SetFocus: Exit Sub
        If TxtTpEIsento = "" Then TxtTpEIsento.SetFocus: Exit Sub
        If TxtTpESt = "" Then TpESt = "000"
        If TxtTpSTributado = "" Then TxtTpSTributado.SetFocus: Exit Sub
        If TxtTpSIsento = "" Then TxtTpSIsento.SetFocus: Exit Sub
        If TxtTpSSt = "" Then TpSSt = "000"
        '************************************************************************************************************************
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
        Imprimir.ReportFileName = CaminhoRelatorio + "ContPisCofins.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContPisCofins"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContPisCofins.Show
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
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Empresa <> TxtEmpresa Then
            SQL = "SELECT Empresa FROM ContPisCofins WHERE Empresa = " + MSqlStr(TxtEmpresa)
            Set TblContPisCofins = AbreTabela.SqlSELECT(SQL)
            If Not (TblContPisCofins.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtEmpresa.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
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
    'Limpa_Campos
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
    TblContPisCofins.MoveFirst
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
    If TblContPisCofins.BOF Then Exit Sub
    TblContPisCofins.MovePrevious
    If TblContPisCofins.BOF Then Exit Sub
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
    If TblContPisCofins.EOF Then Exit Sub
    TblContPisCofins.MoveNext
    If TblContPisCofins.EOF Then Exit Sub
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
    TblContPisCofins.MoveLast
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
    Navega.SelStart = TblContPisCofins.AbsolutePosition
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
    TblContPisCofins.MoveFirst
    TblContPisCofins.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContPisCofins"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Empresa FROM ContPisCofins ORDER BY Empresa"
    Set TblContPisCofins = AbreTabela.SqlSELECT(SQL)
    TblContPisCofins.MoveFirst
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
Private Sub TxtEmpresa_GotFocus()
    If Opcao = "" Then Exit Sub
    TxtEmpresa = TblWorkEmp("Empresa")
    MensStatusBar "[F1]-Grid   [F5]-Folha"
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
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
    SQL = "SELECT Empresa FROM ContPisCofins WHERE Empresa = " + MSqlStr(TxtEmpresa)
    Set TblContPisCofins = AbreTabela.SqlSELECT(SQL)
    If Not (TblContPisCofins.EOF) Then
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
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTpETributado_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTpETributado.SelStart = 0
    TxtTpETributado.SelLength = Len(TxtTpETributado)
    TxtTpETributado.BackColor = &H80000016
End Sub
Private Sub TxtTpETributado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTpETributado = ""
        FocoPoint = True
        Set Foco = Me.TxtTpETributado
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTpETributado_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTpETributado_LostFocus()
    TxtTpETributado.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTpETributado) <> 0 Then
        MascTip = "###": MascCpo = TxtTpETributado: Mascara: TxtTpETributado = MascRet
        DescricaoTpETributado
    End If
End Sub
Private Sub DescricaoTpETributado()
    If TxtTpETributado = "" Then Exit Sub
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTpETributado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTpETributadoDescricao.Caption = MNull(TblCons("Codigo")) + "  " + MNull(TblCons("Nome"))
    Else
        LblTpETributadoDescricao.Caption = ""
        If TxtTpETributado <> "" Then
            MsgBox "TpETributado Não Cadastrado", vbExclamation, "Atenção"
            TxtTpETributado.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTpEIsento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTpEIsento.SelStart = 0
    TxtTpEIsento.SelLength = Len(TxtTpEIsento)
    TxtTpEIsento.BackColor = &H80000016
End Sub
Private Sub TxtTpEIsento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTpEIsento = ""
        FocoPoint = True
        Set Foco = Me.TxtTpEIsento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTpEIsento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTpEIsento_LostFocus()
    TxtTpEIsento.BackColor = &H80000005
    If TxtTpETributado = "" Or TxtTpEIsento = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtTpEIsento) <> 0 Then
        MascTip = "###": MascCpo = TxtTpEIsento: Mascara: TxtTpEIsento = MascRet
        DescricaoTpEIsento
    End If
End Sub
Private Sub DescricaoTpEIsento()
    If TxtTpEIsento = "" Then Exit Sub
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTpEIsento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTpEIsentoDescricao.Caption = MNull(TblCons("Codigo")) + "  " + MNull(TblCons("Nome"))
    Else
        LblTpEIsentoDescricao.Caption = ""
        If TxtTpEIsento <> "" Then
            MsgBox "TpEIsento Não Cadastrado", vbExclamation, "Atenção"
            TxtTpEIsento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTpESt_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTpESt.SelStart = 0
    TxtTpESt.SelLength = Len(TxtTpESt)
    TxtTpESt.BackColor = &H80000016
End Sub
Private Sub TxtTpESt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTpESt = ""
        FocoPoint = True
        Set Foco = Me.TxtTpESt
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTpESt_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTpESt_LostFocus()
    TxtTpESt.BackColor = &H80000005
    If TxtTpESt = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtTpESt) <> 0 Then
        MascTip = "###": MascCpo = TxtTpESt: Mascara: TxtTpESt = MascRet
        DescricaoTpESt
    End If
End Sub
Private Sub DescricaoTpESt()
    If TxtTpESt = "" Then Exit Sub
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTpESt)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Ms = TblCons("Nome")
        CtaDeb = ""
        CtaCre = ""
        If TxtTpESt <> "000" Then
           SQL = " SELECT Descricao FROM ContPlano WHERE Empresa = '01' AND Redutor = " + AspTip + Right(TblCons("Debite"), 7) + AspTip
           Set TblConsCta = AbreTabela.SqlSELECT(SQL)
           If Not (TblConsCta.EOF) Then
              CtaDeb = TblConsCta("Descricao")
           End If
           Set TblConsCta = Nothing
           SQL = " SELECT Descricao FROM ContPlano WHERE Empresa = '01' AND Redutor = " + AspTip + Right(TblCons("Credite"), 7) + AspTip
           Set TblConsCta = AbreTabela.SqlSELECT(SQL)
           If Not (TblConsCta.EOF) Then
              CtaCre = TblConsCta("Descricao")
           End If
           Set TblConsCta = Nothing
           Ms = Ms + vbCrLf + Right(TblCons("Debite"), 7) + " " + TblCons("Debite") + " " + CtaDeb + vbCrLf + Right(TblCons("Credite"), 7) + " " + TblCons("Credite") + " " + CtaCre
        End If
        LblTpEStDescricao.Caption = Ms
    Else
        LblTpEStDescricao.Caption = ""
        If TxtTpESt <> "" Then
            MsgBox "TpESt Não Cadastrado", vbExclamation, "Atenção"
            TxtTpESt.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub

Private Sub TxtTpSTributado_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTpSTributado.SelStart = 0
    TxtTpSTributado.SelLength = Len(TxtTpSTributado)
    TxtTpSTributado.BackColor = &H80000016
End Sub
Private Sub TxtTpSTributado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTpSTributado = ""
        FocoPoint = True
        Set Foco = Me.TxtTpSTributado
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTpSTributado_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTpSTributado_LostFocus()
    TxtTpSTributado.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTpSTributado) <> 0 Then
        MascTip = "###": MascCpo = TxtTpSTributado: Mascara: TxtTpSTributado = MascRet
        DescricaoTpSTributado
    End If
End Sub
Private Sub DescricaoTpSTributado()
    If TxtTpSTributado = "" Then Exit Sub
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTpSTributado)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTpSTributadoDescricao.Caption = MNull(TblCons("Codigo")) + "  " + MNull(TblCons("Nome"))
     Else
        LblTpSTributadoDescricao.Caption = ""
        If TxtTpSTributado <> "" Then
            MsgBox "TpSTributado Não Cadastrado", vbExclamation, "Atenção"
            TxtTpSTributado.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTpSIsento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTpSIsento.SelStart = 0
    TxtTpSIsento.SelLength = Len(TxtTpSIsento)
    TxtTpSIsento.BackColor = &H80000016
End Sub
Private Sub TxtTpSIsento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTpSIsento = ""
        FocoPoint = True
        Set Foco = Me.TxtTpSIsento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTpSIsento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTpSIsento_LostFocus()
    TxtTpSIsento.BackColor = &H80000005
    If TxtTpSTributado = "" Or TxtTpSIsento = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtTpSIsento) <> 0 Then
        MascTip = "###": MascCpo = TxtTpSIsento: Mascara: TxtTpSIsento = MascRet
        DescricaoTpSIsento
    End If
End Sub
Private Sub DescricaoTpSIsento()
    If TxtTpSIsento = "" Then Exit Sub
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTpSIsento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTpSIsentoDescricao.Caption = MNull(TblCons("Codigo")) + "  " + MNull(TblCons("Nome"))
    Else
        LblTpSIsentoDescricao.Caption = ""
        If TxtTpSIsento <> "" Then
            MsgBox "TpSIsento Não Cadastrado", vbExclamation, "Atenção"
            TxtTpSIsento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTpSSt_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTpSSt.SelStart = 0
    TxtTpSSt.SelLength = Len(TxtTpSSt)
    TxtTpSSt.BackColor = &H80000016
End Sub
Private Sub TxtTpSSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTpSSt = ""
        FocoPoint = True
        Set Foco = Me.TxtTpSSt
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTpSSt_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTpSSt_LostFocus()
    TxtTpSSt.BackColor = &H80000005
    If TxtTpSSt = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtTpSSt) <> 0 Then
        MascTip = "###": MascCpo = TxtTpSSt: Mascara: TxtTpSSt = MascRet
        DescricaoTpSSt
    End If
End Sub
Private Sub DescricaoTpSSt()
    If TxtTpSSt = "" Then Exit Sub
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTpSSt)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Ms = TblCons("Nome")
        CtaDeb = ""
        CtaCre = ""
        If TxtTpSSt <> "000" Then
           SQL = " SELECT Descricao FROM ContPlano WHERE Empresa = '01' AND Redutor = " + AspTip + Right(TblCons("Debite"), 7) + AspTip
           Set TblConsCta = AbreTabela.SqlSELECT(SQL)
           If Not (TblConsCta.EOF) Then
              CtaDeb = TblConsCta("Descricao")
           End If
           Set TblConsCta = Nothing
           SQL = " SELECT Descricao FROM ContPlano WHERE Empresa = '01' AND Redutor = " + AspTip + Right(TblCons("Credite"), 7) + AspTip
           Set TblConsCta = AbreTabela.SqlSELECT(SQL)
           If Not (TblConsCta.EOF) Then
              CtaCre = TblConsCta("Descricao")
           End If
           Set TblConsCta = Nothing
           Ms = Ms + vbCrLf + Right(TblCons("Debite"), 7) + " " + TblCons("Debite") + " " + CtaDeb + vbCrLf + Right(TblCons("Credite"), 7) + " " + TblCons("Credite") + " " + CtaCre
        End If
        LblTpSStDescricao.Caption = Ms
    Else
        LblTpSStDescricao.Caption = ""
        If TxtTpSSt <> "" Then
            MsgBox "TpSSt Não Cadastrado", vbExclamation, "Atenção"
            TxtTpSSt.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
