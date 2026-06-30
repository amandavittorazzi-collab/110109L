VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadLocCobranca 
   Caption         =   "Cadastro de Locais de Cobrança"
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
   Icon            =   "FrmCadLocCobranca.frx":0000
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
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1510
         MaxLength       =   2
         TabIndex        =   2
         ToolTipText     =   "Digite o Código do Local ou (EE-Para a Empresa ou CC-Para Assumir o Local do Cadastro do Cliente)"
         Top             =   1020
         Width           =   420
      End
      Begin VB.TextBox TxtBanco 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1510
         MaxLength       =   3
         TabIndex        =   4
         Top             =   1320
         Width           =   580
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   1510
         MaxLength       =   30
         TabIndex        =   7
         Top             =   1620
         Width           =   3600
      End
      Begin VB.TextBox TxtTipoRecebimento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1510
         MaxLength       =   3
         TabIndex        =   9
         Top             =   2220
         Width           =   580
      End
      Begin VB.TextBox TxtTipoDescontos 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1510
         MaxLength       =   3
         TabIndex        =   12
         Top             =   2520
         Width           =   580
      End
      Begin VB.TextBox TxtTipoJuros 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1510
         MaxLength       =   3
         TabIndex        =   15
         Top             =   2820
         Width           =   580
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   17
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
         TabIndex        =   18
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadLocCobranca.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   19
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadLocCobranca.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   20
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
         TabIndex        =   21
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadLocCobranca.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   22
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadLocCobranca.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   23
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadLocCobranca.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   24
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptBanco 
         Caption         =   "Banco"
         Height          =   195
         Left            =   7360
         TabIndex        =   25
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
               Picture         =   "FrmCadLocCobranca.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadLocCobranca.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadLocCobranca.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadLocCobranca.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadLocCobranca.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadLocCobranca.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadLocCobranca.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadLocCobranca.frx":43E0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   120
         TabIndex        =   1
         Top             =   1020
         Width           =   585
      End
      Begin VB.Label LblBanco 
         AutoSize        =   -1  'True
         Caption         =   "&Banco Financeiro:"
         Height          =   210
         Left            =   120
         TabIndex        =   3
         Top             =   1320
         Width           =   1305
      End
      Begin VB.Label LblBancoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2100
         TabIndex        =   5
         Top             =   1320
         Width           =   5895
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   120
         TabIndex        =   6
         Top             =   1620
         Width           =   495
      End
      Begin VB.Label LblTipoRecebimento 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Recebimento:"
         Height          =   210
         Left            =   120
         TabIndex        =   8
         Top             =   2220
         Width           =   1320
      End
      Begin VB.Label LblTipoRecebimentoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2100
         TabIndex        =   10
         Top             =   2220
         Width           =   5895
      End
      Begin VB.Label LblTipoDescontos 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Desconto:"
         Height          =   210
         Left            =   120
         TabIndex        =   11
         Top             =   2520
         Width           =   1080
      End
      Begin VB.Label LblTipoDescontosDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2100
         TabIndex        =   13
         Top             =   2520
         Width           =   5895
      End
      Begin VB.Label LblTipoJuros 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Juros :"
         Height          =   210
         Left            =   120
         TabIndex        =   14
         Top             =   2820
         Width           =   840
      End
      Begin VB.Label LblTipoJurosDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2100
         TabIndex        =   16
         Top             =   2820
         Width           =   5895
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   26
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
Attribute VB_Name = "FrmCadLocCobranca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblCadLocCobranca As Recordset
Dim TblCadLocCobrancaAux As Recordset
Dim Codigo As String
Private Sub Form_Load()
ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Locais de Cobrança"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Locais de Cobrança"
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
    OptBanco.Visible = False
    OptCodigo.Value = False
    OptBanco.Value = False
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
    TxtCodigo.Enabled = True
    TxtBanco.Enabled = True
    TxtNome.Enabled = True
    TxtTipoRecebimento.Enabled = True
    TxtTipoDescontos.Enabled = True
    TxtTipoJuros.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtBanco.Enabled = False
    TxtNome.Enabled = False
    TxtTipoRecebimento.Enabled = False
    TxtTipoDescontos.Enabled = False
    TxtTipoJuros.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadLocCobranca WHERE Codigo = " + AspTip + TblCadLocCobranca("Codigo") + AspTip
    Set TblCadLocCobrancaAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadLocCobrancaAux("Codigo"))) Then TxtCodigo = TblCadLocCobrancaAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadLocCobrancaAux("Banco"))) Then TxtBanco = TblCadLocCobrancaAux("Banco") Else TxtBanco = ""
    If Not (IsNull(TblCadLocCobrancaAux("Nome"))) Then TxtNome = TblCadLocCobrancaAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCadLocCobrancaAux("TipoRecebimento"))) Then TxtTipoRecebimento = TblCadLocCobrancaAux("TipoRecebimento") Else TxtTipoRecebimento = ""
    If Not (IsNull(TblCadLocCobrancaAux("TipoDescontos"))) Then TxtTipoDescontos = TblCadLocCobrancaAux("TipoDescontos") Else TxtTipoDescontos = ""
    If Not (IsNull(TblCadLocCobrancaAux("TipoJuros"))) Then TxtTipoJuros = TblCadLocCobrancaAux("TipoJuros") Else TxtTipoJuros = ""
    DescricaoBanco
    DescricaoTipoRecebimento
    DescricaoTipoDescontos
    DescricaoTipoJuros
    Codigo = TxtCodigo
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Banco": CpoTxt(NCpo) = TxtBanco: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoRecebimento": CpoTxt(NCpo) = TxtTipoRecebimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoDescontos": CpoTxt(NCpo) = TxtTipoDescontos: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoJuros": CpoTxt(NCpo) = TxtTipoJuros: CpoMas(NCpo) = "###"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE FROM CadLocCobranca WHERE Codigo = " + MSqlStr(TxtCodigo)
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = " INSERT INTO CadLocCobranca(" + Chr(13)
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
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadLocCobranca SET " + Chr(13)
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
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtBanco = ""
    TxtNome = ""
    TxtTipoRecebimento = ""
    TxtTipoDescontos = ""
    TxtTipoJuros = ""
    LblBancoDescricao.Caption = ""
    LblTipoRecebimentoDescricao.Caption = ""
    LblTipoDescontosDescricao.Caption = ""
    LblTipoJurosDescricao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    If TxtTipoRecebimento = "" Then TxtTipoRecebimento.SetFocus: Exit Sub
    If TxtTipoDescontos = "" Then TxtTipoDescontos.SetFocus: Exit Sub
    If TxtTipoJuros = "" Then TxtTipoJuros.SetFocus: Exit Sub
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
        CmdAtualizar.Visible = True
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptCodigo.Visible = True
        OptBanco.Visible = True
        Navega.Visible = True
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadLocCobranca.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CadLocCobranca"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        Transfer = ""
        FrmGridCadLocCobranca.Show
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
            SQL = " SELECT Codigo FROM CadLocCobranca WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadLocCobranca = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadLocCobranca.EOF) Then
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
    TblCadLocCobranca.MoveFirst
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
    If TblCadLocCobranca.BOF Then Exit Sub
    TblCadLocCobranca.MovePrevious
    If TblCadLocCobranca.BOF Then Exit Sub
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
    If TblCadLocCobranca.EOF Then Exit Sub
    TblCadLocCobranca.MoveNext
    If TblCadLocCobranca.EOF Then Exit Sub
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
    TblCadLocCobranca.MoveLast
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
    If Navega.Value + Valor >= 0 Or Navega.Value + Valor <= Navega.Max Then
        Navega.SelStart = Navega.Value + Valor
    End If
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
    TblCadLocCobranca.MoveFirst
    TblCadLocCobranca.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM CadLocCobranca"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = MNull(TblCons(0))
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = " SELECT Codigo FROM CadLocCobranca ORDER BY Codigo"
    Set TblCadLocCobranca = AbreTabela.SqlSELECT(SQL)
    TblCadLocCobranca.MoveFirst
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
Private Sub OptBanco_Click()
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM CadLocCobranca"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = MNull(TblCons(0))
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = " SELECT Codigo FROM CadLocCobranca ORDER BY Banco"
    Set TblCadLocCobranca = AbreTabela.SqlSELECT(SQL)
    TblCadLocCobranca.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        TxtCodigo = PSqlRegSeq("CadLocCobranca")
        TxtCodigo.Locked = True
    Else
        TxtCodigo.Locked = False
    End If
    Set TblCadLocCobranca = Nothing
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
        Transfer = ""
        FrmGridCadLocCobranca.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("E") Or KeyAscii = Asc("C") Then Exit Sub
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
    If Not (TxtLocal = "EE" Or TxtLocal = "CC") Then
        MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    End If
    SQL = " SELECT Codigo FROM CadLocCobranca WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadLocCobranca = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadLocCobranca.EOF) Then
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
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtBanco_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtBanco.SelStart = 0
    TxtBanco.SelLength = Len(TxtBanco)
    TxtBanco.BackColor = &H80000016
End Sub
Private Sub TxtBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtBanco = ""
        FocoPoint = True
        Set Foco = Me.TxtBanco
        FrmGridCadBanco.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBanco_LostFocus()
    TxtBanco.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtBanco: Mascara: TxtBanco = MascRet
        DescricaoBanco
    End If
End Sub
Private Sub DescricaoBanco()
    On Error Resume Next
    SQL = " SELECT * FROM CadBanco WHERE Codigo = " + AspTip + TxtBanco + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblBancoDescricao.Caption = TblCons("Nome")
    Else
        LblBancoDescricao.Caption = ""
        If TxtBanco <> "" Then
            MsgBox "Banco Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtBanco.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtNome_GotFocus()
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtTipoRecebimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoRecebimento.SelStart = 0
    TxtTipoRecebimento.SelLength = Len(TxtTipoRecebimento)
    TxtTipoRecebimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoRecebimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoRecebimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoRecebimento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoRecebimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoRecebimento_LostFocus()
    TxtTipoRecebimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoRecebimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoRecebimento: Mascara: TxtTipoRecebimento = MascRet
        DescricaoTipoRecebimento
    End If
End Sub
Private Sub DescricaoTipoRecebimento()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoRecebimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoRecebimentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoRecebimentoDescricao.Caption = ""
        If TxtTipoRecebimento <> "" Then
            MsgBox "TipoRecebimento Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoRecebimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoDescontos_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoDescontos.SelStart = 0
    TxtTipoDescontos.SelLength = Len(TxtTipoDescontos)
    TxtTipoDescontos.BackColor = &H80000016
End Sub
Private Sub TxtTipoDescontos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoDescontos = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoDescontos
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoDescontos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoDescontos_LostFocus()
    TxtTipoDescontos.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoDescontos) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoDescontos: Mascara: TxtTipoDescontos = MascRet
        DescricaoTipoDescontos
    End If
End Sub
Private Sub DescricaoTipoDescontos()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoDescontos + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoDescontosDescricao.Caption = TblCons("Nome")
    Else
        LblTipoDescontosDescricao.Caption = ""
        If TxtTipoDescontos <> "" Then
            MsgBox "TipoDescontos Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoDescontos.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoJuros_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoJuros.SelStart = 0
    TxtTipoJuros.SelLength = Len(TxtTipoJuros)
    TxtTipoJuros.BackColor = &H80000016
End Sub
Private Sub TxtTipoJuros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoJuros = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoJuros
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoJuros_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTipoJuros_LostFocus()
    TxtTipoJuros.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoJuros) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoJuros: Mascara: TxtTipoJuros = MascRet
        DescricaoTipoJuros
    End If
End Sub
Private Sub DescricaoTipoJuros()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoJuros + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoJurosDescricao.Caption = TblCons("Nome")
    Else
        LblTipoJurosDescricao.Caption = ""
        If TxtTipoJuros <> "" Then
            MsgBox "TipoJuros Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoJuros.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
