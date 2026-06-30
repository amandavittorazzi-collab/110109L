VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmVendaStatus 
   Caption         =   "Cadastro de Status de Vendas"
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
   Icon            =   "FrmVendaStatus.frx":0000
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
      Begin VB.TextBox TxtAcrescimo 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4800
         MaxLength       =   9
         TabIndex        =   10
         Top             =   2000
         Width           =   1080
      End
      Begin VB.TextBox TxtSimulacao 
         Alignment       =   2  'Center
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   9750
         MaxLength       =   10
         TabIndex        =   37
         Top             =   4230
         Width           =   1200
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1500
         MaxLength       =   2
         TabIndex        =   2
         Top             =   800
         Width           =   420
      End
      Begin VB.TextBox TxtComissao 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   9
         TabIndex        =   4
         Top             =   1400
         Width           =   1080
      End
      Begin VB.TextBox TxtPrazoDias 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   3
         TabIndex        =   6
         Top             =   1700
         Width           =   580
      End
      Begin VB.TextBox TxtDesconto 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1500
         MaxLength       =   9
         TabIndex        =   8
         Top             =   2000
         Width           =   1080
      End
      Begin VB.TextBox TxtFixoSemana 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1500
         MaxLength       =   1
         TabIndex        =   12
         Top             =   2300
         Width           =   250
      End
      Begin VB.TextBox TxtFixoMes 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1500
         MaxLength       =   1
         TabIndex        =   14
         Top             =   2600
         Width           =   250
      End
      Begin VB.TextBox TxtFaixa 
         Height          =   285
         Left            =   1500
         MaxLength       =   100
         TabIndex        =   16
         Top             =   2900
         Width           =   9500
      End
      Begin VB.TextBox TxtAgruparNotas 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1500
         MaxLength       =   1
         TabIndex        =   18
         Top             =   3200
         Width           =   250
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   285
         Left            =   1500
         MaxLength       =   255
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   20
         Top             =   3500
         Width           =   9500
      End
      Begin VB.TextBox TxtVencimentoBase 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1500
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   22
         Top             =   3900
         Width           =   1200
      End
      Begin VB.TextBox TxtVencimentoReal 
         Alignment       =   2  'Center
         ForeColor       =   &H00008000&
         Height          =   285
         Left            =   9750
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   24
         Top             =   3900
         Width           =   1200
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   25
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
         TabIndex        =   26
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaStatus.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   27
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaStatus.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   28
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
         TabIndex        =   29
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaStatus.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   30
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaStatus.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   31
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmVendaStatus.frx":2612
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   32
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   33
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10740
         Top             =   1200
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
            NumListImages   =   9
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaStatus.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaStatus.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaStatus.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaStatus.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaStatus.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaStatus.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaStatus.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaStatus.frx":49A0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaStatus.frx":4CBC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "&Acrescimo %:"
         Height          =   210
         Left            =   3360
         TabIndex        =   9
         Top             =   1995
         Width           =   1020
      End
      Begin VB.Label LblSimulacao 
         AutoSize        =   -1  'True
         Caption         =   "&Data Simulação"
         Height          =   210
         Left            =   8205
         TabIndex        =   38
         Top             =   4230
         Width           =   1110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Ex.da faixa quando fixo no mês :   01/15-31    16/31P15"
         ForeColor       =   &H00000080&
         Height          =   210
         Left            =   1860
         TabIndex        =   36
         Top             =   2595
         Width           =   4005
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "(2/3/4/5/6)"
         ForeColor       =   &H00000080&
         Height          =   210
         Left            =   1950
         TabIndex        =   35
         Top             =   2295
         Width           =   750
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   120
         TabIndex        =   1
         Top             =   795
         Width           =   585
      End
      Begin VB.Label LblComissao 
         AutoSize        =   -1  'True
         Caption         =   "&Comissao % :"
         Height          =   210
         Left            =   120
         TabIndex        =   3
         Top             =   1395
         Width           =   990
      End
      Begin VB.Label LblPrazoDias 
         AutoSize        =   -1  'True
         Caption         =   "&Prazo Dias :"
         Height          =   210
         Left            =   120
         TabIndex        =   5
         Top             =   1695
         Width           =   870
      End
      Begin VB.Label LblDesconto 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "&Desconto %:"
         Height          =   210
         Left            =   105
         TabIndex        =   7
         Top             =   1995
         Width           =   930
      End
      Begin VB.Label LblFixoSemana 
         AutoSize        =   -1  'True
         Caption         =   "&Fixo na Semana :"
         Height          =   210
         Left            =   120
         TabIndex        =   11
         Top             =   2295
         Width           =   1245
      End
      Begin VB.Label LblFixoMes 
         AutoSize        =   -1  'True
         Caption         =   "&Fixo no Mês :"
         Height          =   210
         Left            =   120
         TabIndex        =   13
         Top             =   2595
         Width           =   960
      End
      Begin VB.Label LblFaixa 
         AutoSize        =   -1  'True
         Caption         =   "&Faixa :"
         Height          =   210
         Left            =   120
         TabIndex        =   15
         Top             =   2895
         Width           =   480
      End
      Begin VB.Label LblAgruparNotas 
         AutoSize        =   -1  'True
         Caption         =   "&Agrupar Notas :"
         Height          =   210
         Left            =   120
         TabIndex        =   17
         Top             =   3195
         Width           =   1155
      End
      Begin VB.Label LblObservacao 
         AutoSize        =   -1  'True
         Caption         =   "&Observações :"
         Height          =   210
         Left            =   120
         TabIndex        =   19
         Top             =   3495
         Width           =   1080
      End
      Begin VB.Label LblVencimentoBase 
         AutoSize        =   -1  'True
         Caption         =   "&Vencimento Base :"
         Height          =   210
         Left            =   120
         TabIndex        =   21
         Top             =   3900
         Width           =   1365
      End
      Begin VB.Label LblVencimentoReal 
         AutoSize        =   -1  'True
         Caption         =   "&Vencimento Real :"
         Height          =   210
         Left            =   8205
         TabIndex        =   23
         Top             =   3900
         Width           =   1305
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   34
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
            Key             =   "CmdSimular"
            Object.ToolTipText     =   "Simulador"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmVendaStatus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblVendaStatus As Recordset
Dim TblVendaStatusAux As Recordset
Dim Codigo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    Ajustar
    If Transfer = "APENAS CALCULO" Then Transfer = "": Unload Me: Exit Sub
    Me.Show
    Set TblCons = Nothing
    If UsuarioOracle <> CaminhoOracle Then
        SQL = " SELECT TABLE_NAME FROM ALL_TABLES WHERE  TABLE_NAME = " + AspTip + UCase("VendaStatus") + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " OWNER = " + MSqlStr(UsuarioOracle)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            '****************************************************************************************************************
            SQL = "CREATE TABLE " + UsuarioOracle + ".VendaStatus AS Select * FROM " + CaminhoOracle + ".VendaStatus"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************
        End If
        SQL = " SELECT COUNT(*) FROM " + UsuarioOracle + ".VendaStatus "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            '****************************************************************************************************************
            SQL = "DROP TABLE " + UsuarioOracle + ".VendaStatus"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************
            SQL = "CREATE TABLE " + UsuarioOracle + ".VendaStatus AS Select * FROM " + CaminhoOracle + ".VendaStatus"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    If UsuarioOracle <> CaminhoOracle Then
        On Error Resume Next
        '************************************************************************************************************************
        SQL = "DROP TABLE " + UsuarioOracle + ".VendaStatus"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE TABLE " + UsuarioOracle + ".VendaStatus AS Select * FROM " + CaminhoOracle + ".VendaStatus"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    SQL = "UPDATE " + UsuarioOracle + ".VendaStatus SET Ajustado = " + MSqlDat(TblWorkEmp("Data"))
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub AjustarUsuario()
    If UsuarioOracle <> CaminhoOracle Then
        On Error Resume Next
        '************************************************************************************************************************
        SQL = "DROP TABLE " + UsuarioOracle + ".VendaStatus"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE TABLE " + UsuarioOracle + ".VendaStatus AS Select * FROM " + CaminhoOracle + ".VendaStatus"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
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
    TlbOpcoes.Buttons(11).Enabled = True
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
    LblSimulacao.Visible = False
    TxtSimulacao.Visible = False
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
    TlbOpcoes.Buttons(11).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtComissao.Enabled = True
    TxtPrazoDias.Enabled = True
    TxtDesconto.Enabled = True
    TxtAcrescimo.Enabled = True
    TxtFixoSemana.Enabled = True
    TxtFixoMes.Enabled = True
    TxtFaixa.Enabled = True
    TxtAgruparNotas.Enabled = True
    TxtObservacao.Enabled = True
    TxtVencimentoBase.Enabled = True
    TxtVencimentoReal.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtComissao.Enabled = False
    TxtPrazoDias.Enabled = False
    TxtDesconto.Enabled = False
    TxtAcrescimo.Enabled = False
    TxtFixoSemana.Enabled = False
    TxtFixoMes.Enabled = False
    TxtFaixa.Enabled = False
    TxtAgruparNotas.Enabled = False
    TxtObservacao.Enabled = False
    TxtVencimentoBase.Enabled = False
    TxtVencimentoReal.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM VendaStatus WHERE Codigo = " + AspTip + TblVendaStatus("Codigo") + AspTip
    Set TblVendaStatusAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblVendaStatusAux("Codigo"))) Then TxtCodigo = Trim(TblVendaStatusAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblVendaStatusAux("Comissao"))) Then MascTip = "9999#,###": MascCpo = TblVendaStatusAux("Comissao"): Mascara: TxtComissao = MascRet
    If Not (IsNull(TblVendaStatusAux("PrazoDias"))) Then MascTip = "99#": MascCpo = TblVendaStatusAux("PrazoDias"): Mascara: TxtPrazoDias = MascRet
    If Not (IsNull(TblVendaStatusAux("Desconto"))) Then MascTip = "9999#,###": MascCpo = TblVendaStatusAux("Desconto"): Mascara: TxtDesconto = MascRet
    If Not (IsNull(TblVendaStatusAux("Acrescimo"))) Then MascTip = "9999#,###": MascCpo = TblVendaStatusAux("Acrescimo"): Mascara: TxtAcrescimo = MascRet
    If Not (IsNull(TblVendaStatusAux("FixoSemana"))) Then TxtFixoSemana = Trim(TblVendaStatusAux("FixoSemana")) Else TxtFixoSemana = ""
    If Not (IsNull(TblVendaStatusAux("FixoMes"))) Then TxtFixoMes = Trim(TblVendaStatusAux("FixoMes")) Else TxtFixoMes = ""
    If Not (IsNull(TblVendaStatusAux("Faixa"))) Then TxtFaixa = Trim(TblVendaStatusAux("Faixa")) Else TxtFaixa = ""
    If Not (IsNull(TblVendaStatusAux("AgruparNotas"))) Then TxtAgruparNotas = Trim(TblVendaStatusAux("AgruparNotas")) Else TxtAgruparNotas = ""
    If Not (IsNull(TblVendaStatusAux("Observacao"))) Then TxtObservacao = Trim(TblVendaStatusAux("Observacao")) Else TxtObservacao = ""
    If Not (IsNull(TblVendaStatusAux("VencimentoBase"))) Then TxtVencimentoBase = Trim(TblVendaStatusAux("VencimentoBase")) Else TxtVencimentoBase = ""
    If Not (IsNull(TblVendaStatusAux("VencimentoReal"))) Then TxtVencimentoReal = Trim(TblVendaStatusAux("VencimentoReal")) Else TxtVencimentoReal = ""
    Codigo = TxtCodigo
    Calcular
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Base": CpoTxt(NCpo) = "V": CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Comissao": CpoTxt(NCpo) = TxtComissao: CpoMas(NCpo) = "9999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "PrazoDias": CpoTxt(NCpo) = TxtPrazoDias: CpoMas(NCpo) = "99#"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Desconto": CpoTxt(NCpo) = TxtDesconto: CpoMas(NCpo) = "9999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Acrescimo": CpoTxt(NCpo) = TxtAcrescimo: CpoMas(NCpo) = "9999#.###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "FixoSemana": CpoTxt(NCpo) = TxtFixoSemana: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "FixoMes": CpoTxt(NCpo) = TxtFixoMes: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Faixa": CpoTxt(NCpo) = TxtFaixa: CpoMas(NCpo) = "A100"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "AgruparNotas": CpoTxt(NCpo) = TxtAgruparNotas: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "VencimentoBase": CpoTxt(NCpo) = TxtVencimentoBase: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "VencimentoReal": CpoTxt(NCpo) = TxtVencimentoReal: CpoMas(NCpo) = "##/##/####"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE FROM " + CaminhoOracle + ".VendaStatus WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        AjustarUsuario
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        SQL = " SELECT Max(Codigo) FROM " + CaminhoOracle + ".VendaStatus"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxCodigo = 0
        If Not (TblCons.EOF) Then MaxCodigo = MNull(TblCons(0))
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = " SELECT * FROM " + CaminhoOracle + ".VendaStatus WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If MVal(TxtCodigo) < Val(MaxCodigo) Then TxtCodigo = MaxCodigo
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            CpoTxt(1) = TxtCodigo
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO " + CaminhoOracle + ".VendaStatus(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + CpoTmp(A)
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
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        AjustarUsuario
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE " + CaminhoOracle + ".VendaStatus SET " + Chr(13)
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
        AjustarUsuario
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtComissao = ""
    TxtPrazoDias = ""
    TxtDesconto = ""
    TxtAcrescimo = ""
    TxtFixoSemana = ""
    TxtFixoMes = ""
    TxtFaixa = ""
    TxtAgruparNotas = ""
    TxtObservacao = ""
    TxtVencimentoBase = ""
    TxtVencimentoReal = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtComissao = "" Then TxtComissao.SetFocus: Exit Sub
    If TxtPrazoDias = "" Then TxtPrazoDias.SetFocus: Exit Sub
    If TxtDesconto = "" Then TxtDesconto = "0,00"
    If TxtAcrescimo = "" Then TxtAcrescimo = "0,00"
    'If TxtFixoSemana = "" Then TxtFixoSemana.SetFocus: Exit Sub
    'If TxtFixoMes = "" Then TxtFixoMes.SetFocus: Exit Sub
    'If TxtFaixa = "" Then TxtFaixa.SetFocus: Exit Sub
    'If TxtAgruparNotas = "" Then TxtAgruparNotas.SetFocus: Exit Sub
    If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    If TxtVencimentoBase = "" Then TxtVencimentoBase.SetFocus: Exit Sub
    If TxtVencimentoReal = "" Then TxtVencimentoReal.SetFocus: Exit Sub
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
    If Button.Key = "CmdSimular" Then
        Opcao = "S"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        LblSimulacao.Visible = True
        TxtSimulacao.Visible = True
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
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "VendaStatus.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de VendaStatus"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridVendaStatus.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM VendaStatus WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblVendaStatus = AbreTabela.SqlSELECT(SQL)
            If Not (TblVendaStatus.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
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
    If Opcao = "V" Or Opcao = "S" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    If Opcao <> "I" Then
        Limpa_Campos
    End If
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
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
    TblVendaStatus.MoveFirst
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
    If TblVendaStatus.BOF Then Exit Sub
    TblVendaStatus.MovePrevious
    If TblVendaStatus.BOF Then Exit Sub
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
    If TblVendaStatus.EOF Then Exit Sub
    TblVendaStatus.MoveNext
    If TblVendaStatus.EOF Then Exit Sub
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
    TblVendaStatus.MoveLast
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
    Navega.SelStart = TblVendaStatus.AbsolutePosition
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
    TblVendaStatus.MoveFirst
    TblVendaStatus.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM VendaStatus"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = MNull(TblCons(0))
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM VendaStatus ORDER BY Codigo"
    Set TblVendaStatus = AbreTabela.SqlSELECT(SQL)
    TblVendaStatus.MoveFirst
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
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM VendaStatus"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = MNull(TblCons(0))
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM VendaStatus ORDER BY Nome"
    Set TblVendaStatus = AbreTabela.SqlSELECT(SQL)
    TblVendaStatus.MoveFirst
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
    If Opcao = "I" Then
        SQL = " SELECT Max(VendaStatus.Codigo) AS Codigo FROM VendaStatus WHERE Codigo <'99'"
        Set TblVendaStatus = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblVendaStatus("Codigo")) Then
            TxtCodigo = "1"
        Else
            TxtCodigo = CStr(Val(TblVendaStatus("Codigo")) + 1)
        End If
        MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    End If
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
        FrmGridVendaStatus.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    SQL = " SELECT Codigo FROM VendaStatus WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblVendaStatus = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaStatus.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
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
        If Opcao = "S" Then
            Ler_Tabela
            TxtSimulacao.SetFocus
            Gravar.Enabled = True
            Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Or Opcao = "S" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtComissao_GotFocus()
    TxtComissao.SelStart = 0
    TxtComissao.SelLength = Len(TxtComissao)
    TxtComissao.BackColor = &H80000016
End Sub
Private Sub TxtComissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtComissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComissao_LostFocus()
    TxtComissao.BackColor = &H80000005
    If Len(TxtComissao) <> 0 Then
        MascTip = "9999#,###": MascCpo = TxtComissao: Mascara: TxtComissao = MascRet
    End If
End Sub
Private Sub TxtPrazoDias_GotFocus()
    TxtPrazoDias.SelStart = 0
    TxtPrazoDias.SelLength = Len(TxtPrazoDias)
    TxtPrazoDias.BackColor = &H80000016
End Sub
Private Sub TxtPrazoDias_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPrazoDias_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPrazoDias_LostFocus()
    TxtPrazoDias.BackColor = &H80000005
    If Len(TxtPrazoDias) <> 0 Then
        MascTip = "99#": MascCpo = TxtPrazoDias: Mascara: TxtPrazoDias = MascRet
        Calcular
    End If
End Sub
Private Sub TxtDesconto_GotFocus()
    TxtDesconto.SelStart = 0
    TxtDesconto.SelLength = Len(TxtDesconto)
    TxtDesconto.BackColor = &H80000016
End Sub
Private Sub TxtDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDesconto_LostFocus()
    TxtDesconto.BackColor = &H80000005
    If Len(TxtDesconto) <> 0 Then
        MascTip = "9999#,###": MascCpo = TxtDesconto: Mascara: TxtDesconto = MascRet
    End If
End Sub
Private Sub TxtAcrescimo_GotFocus()
    TxtAcrescimo.SelStart = 0
    TxtAcrescimo.SelLength = Len(TxtAcrescimo)
    TxtAcrescimo.BackColor = &H80000016
End Sub
Private Sub TxtAcrescimo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAcrescimo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAcrescimo_LostFocus()
    TxtAcrescimo.BackColor = &H80000005
    If Len(TxtAcrescimo) <> 0 Then
        MascTip = "9999#,###": MascCpo = TxtAcrescimo: Mascara: TxtAcrescimo = MascRet
    End If
End Sub
Private Sub TxtFixoSemana_GotFocus()
    TxtFixoSemana.SelStart = 0
    TxtFixoSemana.SelLength = Len(TxtFixoSemana)
    TxtFixoSemana.BackColor = &H80000016
End Sub
Private Sub TxtFixoSemana_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFixoSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("2") Or KeyAscii > Asc("6") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFixoSemana_LostFocus()
    TxtFixoSemana.BackColor = &H80000005
    Calcular
End Sub
Private Sub TxtFixoMes_DblClick()
    If Trim(TxtFixoMes) = "" Then TxtFixoMes = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtFixoMes) = "X" Then TxtFixoMes = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFixoMes_GotFocus()
    TxtFixoMes.SelStart = 0
    TxtFixoMes.SelLength = Len(TxtFixoMes)
    TxtFixoMes.BackColor = &H80000016
End Sub
Private Sub TxtFixoMes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFixoMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtFixoMes_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFixoMes_LostFocus()
    TxtFixoMes.BackColor = &H80000005
    If TxtFixoMes = "" Then
        TxtFaixa = ""
    End If
    Calcular
End Sub
Private Sub TxtFaixa_GotFocus()
    TxtFaixa.SelStart = 0
    TxtFaixa.SelLength = Len(TxtFaixa)
    TxtFaixa.BackColor = &H80000016
End Sub
Private Sub TxtFaixa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFaixa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = Asc("P") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc(" ") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFaixa_LostFocus()
    TxtFaixa.BackColor = &H80000005
    If Len(Trim(TxtFaixa)) <> 0 Then
        TxtPrazoDias = "0"
    End If
    Calcular
End Sub
Private Sub TxtAgruparNotas_DblClick()
    If Trim(TxtAgruparNotas) = "" Then TxtAgruparNotas = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtAgruparNotas) = "X" Then TxtAgruparNotas = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtAgruparNotas_GotFocus()
    TxtAgruparNotas.SelStart = 0
    TxtAgruparNotas.SelLength = Len(TxtAgruparNotas)
    TxtAgruparNotas.BackColor = &H80000016
End Sub
Private Sub TxtAgruparNotas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAgruparNotas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtAgruparNotas_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAgruparNotas_LostFocus()
    TxtAgruparNotas.BackColor = &H80000005
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtVencimentoBase_GotFocus()
    If Opcao = "I" And TxtCodigo <> "" And (TxtVencimentoBase = "" Or MVal(TxtVencimentoBase) = 0) Then
        TxtVencimentoBase = CStr(TblWorkEmp("Data"))
    End If
    TxtVencimentoBase.SelStart = 0
    TxtVencimentoBase.SelLength = Len(TxtVencimentoBase)
    TxtVencimentoBase.BackColor = &H80000016
End Sub
Private Sub TxtVencimentoBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVencimentoBase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVencimentoBase_LostFocus()
    TxtVencimentoBase.BackColor = &H80000005
    If Len(TxtVencimentoBase) <> 0 Then
        Set Foco = Me.TxtVencimentoBase
        MascTip = "##/##/####": MascCpo = TxtVencimentoBase: Mascara: TxtVencimentoBase = MascRet
    End If
End Sub
Private Sub TxtVencimentoReal_GotFocus()
    If Opcao = "I" And TxtCodigo <> "" And (TxtVencimentoReal = "" Or MVal(TxtVencimentoReal) = 0) Then
        TxtVencimentoReal = CStr(TblWorkEmp("Data"))
    End If
    TxtVencimentoReal.SelStart = 0
    TxtVencimentoReal.SelLength = Len(TxtVencimentoReal)
    TxtVencimentoReal.BackColor = &H80000016
End Sub
Private Sub TxtVencimentoReal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVencimentoReal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVencimentoReal_LostFocus()
    TxtVencimentoReal.BackColor = &H80000005
    If Len(TxtVencimentoReal) <> 0 Then
        Set Foco = Me.TxtVencimentoReal
        MascTip = "##/##/####": MascCpo = TxtVencimentoReal: Mascara: TxtVencimentoReal = MascRet
    End If
End Sub
Private Sub Calcular()
    If TxtCodigo = "" Then Exit Sub
    If MVal(TxtSimulacao) = "00" Then TxtSimulacao = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    If Len(Trim(TxtFaixa)) <> 0 Then
        TxtPrazoDias = "0"
    End If
    If Opcao <> "S" Then
        TxtVencimentoBase = Format(TblWorkEmp("Data") + MVal(TxtPrazoDias), "DD/MM/YYYY")
        TxtVencimentoReal = Format(TblWorkEmp("Data") + MVal(TxtPrazoDias), "DD/MM/YYYY")
    Else
        TxtVencimentoBase = Format(CDate(TxtSimulacao) + MVal(TxtPrazoDias), "DD/MM/YYYY")
        TxtVencimentoReal = Format(CDate(TxtSimulacao) + MVal(TxtPrazoDias), "DD/MM/YYYY")
    End If
    If TxtFixoMes = "X" Then
        DiaVen = Left(TxtVencimentoReal, 2)
        MesVen = Mid(TxtVencimentoReal, 4, 2)
        AnoVen = Right(TxtVencimentoReal, 4)
        Barra = 0
100
        Barra = InStr(Barra + 1, TxtFaixa, "/")
        If Barra = 0 Then GoTo 300
        DiaMin = Mid(TxtFaixa, Barra - 2, 2)
        DiaMax = Mid(TxtFaixa, Barra + 1, 2)
        MesPrx = Mid(TxtFaixa, Barra + 3, 1)
        DttVen = Mid(TxtFaixa, Barra + 4, 2)
        If DiaVen >= DiaMin And DiaVen <= DiaMax Then GoTo 200
        GoTo 100
200
        DiaVen = DttVen
        If MesPrx = "P" Then
            MesVen = MesVen + 1
            If MesVen = 13 Then
                MesVen = 1
                AnoVen = AnoVen + 1
            End If
        End If
        MascTip = "##": MascCpo = DiaVen: Mascara: DiaVen = MascRet
        MascTip = "##": MascCpo = MesVen: Mascara: MesVen = MascRet
        MascTip = "####": MascCpo = AnoVen: Mascara: AnoVen = MascRet
        TxtVencimentoReal = DiaVen + "/" + MesVen + "/" + AnoVen
        If TxtVencimentoReal <= TxtVencimentoBase Then
            MesVen = MesVen + 1
            If MesVen = 13 Then
                MesVen = 1
                AnoVen = AnoVen + 1
            End If
            MascTip = "##": MascCpo = DiaVen: Mascara: DiaVen = MascRet
            MascTip = "##": MascCpo = MesVen: Mascara: MesVen = MascRet
            MascTip = "####": MascCpo = AnoVen: Mascara: AnoVen = MascRet
            TxtVencimentoReal = DiaVen + "/" + MesVen + "/" + AnoVen
        End If
    End If
300
    If TxtFixoSemana <> "" Then
        For A = 0 To 6
            Sem = UCase(Left(Format(CDate(TxtVencimentoReal) + A, "Long Date"), 3))
            If Sem = "SUN" Or Sem = "DOM" Then DiaSem = "1"
            If Sem = "MON" Or Sem = "SEG" Then DiaSem = "2"
            If Sem = "TUE" Or Sem = "TER" Then DiaSem = "3"
            If Sem = "WED" Or Sem = "QUA" Then DiaSem = "4"
            If Sem = "THU" Or Sem = "QUI" Then DiaSem = "5"
            If Sem = "FRY" Or Sem = "SEX" Then DiaSem = "6"
            If Sem = "SAT" Or Sem = "SÁB" Then DiaSem = "7"
            If DiaSem = TxtFixoSemana Then
                TxtVencimentoReal = Format(CDate(TxtVencimentoReal) + A, "DD/MM/YYYY")
                Exit For
            End If
        Next A
    End If
    If Mid(TxtVencimentoReal, 4, 2) = "02" And Left(TxtVencimentoReal, 2) > "28" Then
        TxtVencimentoReal = "28/02/" + Right(TxtVencimentoReal, 4)
    End If
    If Mid(TxtVencimentoReal, 1, 2) = "00" Then
        TxtVencimentoReal = "01/" + Mid(TxtVencimentoReal, 4)
    End If
    If Left(TxtVencimentoReal, 2) <= Left(MDataUlt(Mid(TxtVencimentoReal, 4, 2) + Right(TxtVencimentoReal, 2)), 2) Then
        DataBase = CDate(TxtVencimentoReal) - 1
    Else
        DataBase = MDataUlt(Mid(TxtVencimentoReal, 4, 2) + Right(TxtVencimentoReal, 2))
    End If
    FeriadoOk = False
500
    DataBase = CDate(DataBase) + 1
    Sem = UCase(Left(Format(DataBase, "Long Date"), 3))
    If Not (Sem = "SÁB" Or Sem = "DOM" Or Sem = "SAT" Or Sem = "SUN") Then
        MascTip = "##/##/####": MascCpo = DataBase: Mascara
        SQL = " SELECT * FROM CadFeriado WHERE Data = " + MascRetSql
        AbreTabela.SqlSELECT (SQL)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            TxtVencimentoReal = Format(CDate(DataBase), "DD/MM/YYYY")
            If FeriadoOk = False Then
                Exit Sub
            Else
                GoTo 300
            End If
        Else
            FeriadoOk = True
        End If
    End If
    GoTo 500
End Sub
Private Sub Ajustar()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM VendaStatus ORDER BY Codigo"
    Set TblVendaStatus = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaStatus.EOF) Then
        TblVendaStatus.MoveFirst
        While Not (TblVendaStatus.EOF)
            Ler_Tabela
            Calcular
            '********************************************************************************************************************
            SQL = "UPDATE VendaStatus SET "
            MascTip = "##/##/####": MascCpo = TxtVencimentoBase: Mascara
            SQL = SQL + " VencimentoBase = " + MascRetSql + ", "
            MascTip = "##/##/####": MascCpo = TxtVencimentoReal: Mascara
            SQL = SQL + " VencimentoReal = " + MascRetSql
            SQL = SQL + " WHERE"
            SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblVendaStatus.MoveNext
        Wend
    End If
    Set TblVendaStatus = Nothing
    Screen.MousePointer = 0
    Limpa_Campos
End Sub
Private Sub TxtSimulacao_GotFocus()
    If (TxtSimulacao = "" Or MVal(TxtSimulacao) = 0) Then
        TxtSimulacao = CStr(TblWorkEmp("Data"))
    End If
    TxtSimulacao.SelStart = 0
    TxtSimulacao.SelLength = Len(TxtSimulacao)
    TxtSimulacao.BackColor = &H80000016
End Sub
Private Sub TxtSimulacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSimulacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "##/##/####": MascCpo = TxtSimulacao: Mascara: TxtSimulacao = MascRet
        Calcular
        TxtSimulacao.SelStart = 0
        TxtSimulacao.SelLength = Len(TxtSimulacao)
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSimulacao_LostFocus()
    TxtSimulacao.BackColor = &H80000005
    If Len(TxtSimulacao) <> 0 Then
        Set Foco = Me.TxtSimulacao
        MascTip = "##/##/####": MascCpo = TxtSimulacao: Mascara: TxtSimulacao = MascRet
    End If
End Sub
