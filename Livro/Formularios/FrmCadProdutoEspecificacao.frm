VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadProdutoEspecificacao 
   Caption         =   "Cadastro de Especificações/Setor de Produtos"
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
   Icon            =   "FrmCadProdutoEspecificacao.frx":0000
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
      Begin VB.TextBox TxtTipoMovimentoEntrada 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1600
         MaxLength       =   3
         TabIndex        =   9
         ToolTipText     =   "Utilizado nas Entradas de Devolução para Estoque de Suprimentos"
         Top             =   2820
         Width           =   500
      End
      Begin VB.TextBox TxtTipoMovimentoSaida 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1600
         MaxLength       =   3
         TabIndex        =   6
         ToolTipText     =   "Utilizado nas Saídas de Requisição de Suprimentos"
         Top             =   2520
         Width           =   500
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1600
         MaxLength       =   3
         TabIndex        =   2
         Top             =   1920
         Width           =   615
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   1600
         MaxLength       =   30
         TabIndex        =   4
         Top             =   2220
         Width           =   3600
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   11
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
         TabIndex        =   12
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoEspecificacao.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   13
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoEspecificacao.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   14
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
         TabIndex        =   15
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoEspecificacao.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   16
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoEspecificacao.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   17
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadProdutoEspecificacao.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   18
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   19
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
               Picture         =   "FrmCadProdutoEspecificacao.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEspecificacao.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEspecificacao.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEspecificacao.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEspecificacao.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEspecificacao.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEspecificacao.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoEspecificacao.frx":43E0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblTipoMovimentoEntradaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2100
         TabIndex        =   10
         Top             =   2820
         Width           =   3900
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Mov.Entrada:"
         Height          =   195
         Left            =   180
         TabIndex        =   8
         Top             =   2820
         Width           =   1320
      End
      Begin VB.Label LblVinculo 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Mov.Saída:"
         Height          =   195
         Left            =   195
         TabIndex        =   5
         Top             =   2520
         Width           =   1200
      End
      Begin VB.Label LblTipoMovimentoSaidaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2100
         TabIndex        =   7
         Top             =   2520
         Width           =   3900
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Codigo :"
         Height          =   195
         Left            =   190
         TabIndex        =   1
         Top             =   1920
         Width           =   585
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   195
         Left            =   190
         TabIndex        =   3
         Top             =   2220
         Width           =   510
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   20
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
Attribute VB_Name = "FrmCadProdutoEspecificacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim A
Dim Opcao As String
Dim TblCadProdutoEspecificacao As Recordset
Dim TblCadProdutoEspecificacaoAux As Recordset
Dim Codigo As String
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
    OptNome.Visible = False
    OptCodigo.Value = False
    OptNome.Value = False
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
    TxtNome.Enabled = True
    TxtTipoMovimentoSaida.Enabled = True
    TxtTipoMovimentoEntrada.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtTipoMovimentoSaida.Enabled = False
    TxtTipoMovimentoEntrada.Enabled = False
End Sub
Private Sub Ler_Tabela()
    'On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadProdutoEspecificacao WHERE Codigo = " + AspTip + TblCadProdutoEspecificacao("Codigo") + AspTip
    SQLExecutar SQL
    Set TblCadProdutoEspecificacaoAux = Comando.Execute
    If Not (IsNull(TblCadProdutoEspecificacaoAux("Codigo"))) Then TxtCodigo = Trim(TblCadProdutoEspecificacaoAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCadProdutoEspecificacaoAux("Nome"))) Then TxtNome = Trim(TblCadProdutoEspecificacaoAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblCadProdutoEspecificacaoAux("TipoMovimentoSaida"))) Then TxtTipoMovimentoSaida = Trim(TblCadProdutoEspecificacaoAux("TipoMovimentoSaida")) Else TxtTipoMovimentoSaida = ""
    If Not (IsNull(TblCadProdutoEspecificacaoAux("TipoMovimentoEntrada"))) Then TxtTipoMovimentoEntrada = Trim(TblCadProdutoEspecificacaoAux("TipoMovimentoEntrada")) Else TxtTipoMovimentoEntrada = ""
    DescricaoTipoMovimentoSaida
    DescricaoTipoMovimentoEntrada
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
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "###"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A30"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoMovimentoSaida": CpoTxt(NCpo) = TxtTipoMovimentoSaida: CpoMas(NCpo) = "###"
   NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoMovimentoEntrada": CpoTxt(NCpo) = TxtTipoMovimentoEntrada: CpoMas(NCpo) = "###"
   If Opcao = "E" Then
       Screen.MousePointer = vbHourglass
       SQL = " DELETE FROM CadProdutoEspecificacao WHERE Codigo = " + MSqlStr(TxtCodigo)
       SQLExecutar (SQL)
       Comando.Execute
       Screen.MousePointer = 0
       Exit Sub
   End If
   If Opcao = "I" Then
       Screen.MousePointer = vbHourglass
       '*********************** MULTIUSUARIO ***************************
       Mult = False
10     SQL = " SELECT * FROM CadProdutoEspecificacao WHERE Codigo = " + MSqlStr(TxtCodigo)
       SQLExecutar SQL
       Set TblCons = Comando.Execute
       If Not (TblCons.EOF) Then
           Set TblCons = Nothing
           Mult = True
           TxtCodigo = CStr(Val(TxtCodigo) + 1)
           MascTip = "###": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
           CpoTxt(1) = TxtCodigo
           GoTo 10
       End If
       Set TblCons = Nothing
       SQL = " INSERT INTO CadProdutoEspecificacao(" + Chr(13)
       CpoOk = False
       For A = 1 To NCpo
           If Trim(CpoTxt(A)) <> "" Then
               If CpoOk = True Then SQL = SQL + " , " + Chr(13)
               CpoOk = True
               SQL = SQL + CpoTmp(A)
            End If
       Next A
   SQL = SQL + " , " + Chr(13)
   SQL = SQL + "UltimaAlteracao"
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
   SQL = SQL + " , " + Chr(13)
   MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
   SQL = SQL + MascRetSql
       SQL = SQL + " )" + Chr(13)
       SQLExecutar (SQL)
       Comando.Execute
       Screen.MousePointer = 0
       If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
       Exit Sub
   End If
   If Opcao <> "I" Then
       Screen.MousePointer = vbHourglass
       SQL = "UPDATE CadProdutoEspecificacao SET " + Chr(13)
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
   SQL = SQL + " , " + Chr(13)
       SQL = SQL + "UltimaAlteracao = "
       MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
       SQL = SQL + MascRetSql
       SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
       SQLExecutar (SQL)
       Comando.Execute
       Screen.MousePointer = 0
   End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtNome = ""
    TxtTipoMovimentoSaida = ""
    LblTipoMovimentoSaidaDescricao = ""
    TxtTipoMovimentoEntrada = ""
    LblTipoMovimentoEntradaDescricao = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    If TxtTipoMovimentoSaida = "" Then TxtTipoMovimentoSaida.SetFocus: Exit Sub
    If TxtTipoMovimentoEntrada = "" Then TxtTipoMovimentoEntrada.SetFocus: Exit Sub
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
       OptNome.Visible = True
       Navega.Visible = True
       OptCodigo.SetFocus
   End If
   If Button.Key = "CmdListar" Then
      Screen.MousePointer = vbHourglass
      Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
      Imprimir.ReportFileName = CaminhoRelatorio + "CadProdutoEspecificacao.Rpt"
      If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
      Imprimir.WindowTitle = "Relatório de Cadastro de CadProdutoEspecificacao"
      Imprimir.Action = 1
      Screen.MousePointer = 0
   End If
   If Button.Key = "CmdGrid" Then
       FrmGridCadProdutoEspecificacao.Show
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
             SQL = " SELECT Codigo FROM CadProdutoEspecificacao Where Codigo = " + MSqlStr(TxtCodigo)
             SQLExecutar (SQL)
             Set TblCadProdutoEspecificacao = Comando.Execute
             If Not (TblCadProdutoEspecificacao.EOF) Then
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
    TblCadProdutoEspecificacao.MoveFirst
    Ler_Tabela
    NavegaPosicao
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
    If TblCadProdutoEspecificacao.BOF Then Exit Sub
    TblCadProdutoEspecificacao.MovePrevious
    If TblCadProdutoEspecificacao.BOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao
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
    If TblCadProdutoEspecificacao.EOF Then Exit Sub
    TblCadProdutoEspecificacao.MoveNext
    If TblCadProdutoEspecificacao.EOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao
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
    TblCadProdutoEspecificacao.MoveLast
    Ler_Tabela
    NavegaPosicao
End Sub
Private Sub Ultimo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub NavegaPosicao()
    On Error Resume Next
    Navega.SelStart = TblCadProdutoEspecificacao.AbsolutePosition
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
    TblCadProdutoEspecificacao.MoveFirst
    TblCadProdutoEspecificacao.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
   Screen.MousePointer = vbHourglass
   On Error Resume Next
   Navega.Min = 1
   SQL = " SELECT Count(*) FROM CadProdutoEspecificacao"
   SQLExecutar (SQL)
   Set TblCons = Comando.Execute
   If Not IsNull(TblCons(0)) Then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End If
   Set TblCons = Nothing
   '-----------------------------------------------------------------------------------------
   SQL = " SELECT Codigo FROM CadProdutoEspecificacao ORDER BY Codigo"
   SQLExecutar (SQL)
   Set TblCadProdutoEspecificacao = Comando.Execute
   TblCadProdutoEspecificacao.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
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
   Navega.Min = 1
   SQL = " SELECT Count(*) FROM CadProdutoEspecificacao"
   SQLExecutar (SQL)
   Set TblCons = Comando.Execute
   If Not IsNull(TblCons(0)) Then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End If
   Set TblCons = Nothing
   '-----------------------------------------------------------------------------------------
   SQL = " SELECT Codigo FROM CadProdutoEspecificacao ORDER BY Nome"
   SQLExecutar (SQL)
   Set TblCadProdutoEspecificacao = Comando.Execute
   TblCadProdutoEspecificacao.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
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
        SQL = " SELECT Max(CadProdutoEspecificacao.Codigo) AS Codigo FROM CadProdutoEspecificacao"
        SQLExecutar SQL
        Set TblCadProdutoEspecificacao = Comando.Execute
        If IsNull(TblCadProdutoEspecificacao("Codigo")) Then
           TxtCodigo = "1"
        Else
           TxtCodigo = CStr(Val(TblCadProdutoEspecificacao("Codigo")) + 1)
        End If
        MascTip = "###": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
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
       FrmGridCadProdutoEspecificacao.Show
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
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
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
    MascTip = "###": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    SQL = " SELECT Codigo FROM CadProdutoEspecificacao Where Codigo = " + MSqlStr(TxtCodigo)
    SQLExecutar (SQL)
    Set TblCadProdutoEspecificacao = Comando.Execute
    If Not (TblCadProdutoEspecificacao.EOF) Then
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
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtTipoMovimentoSaida_GotFocus()
    MensStatusBar "[F1]-Grid"
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimentoSaida.SelStart = 0
    TxtTipoMovimentoSaida.SelLength = Len(TxtTipoMovimentoSaida)
    TxtTipoMovimentoSaida.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimentoSaida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimentoSaida = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimentoSaida
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoMovimentoSaida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtTipoMovimentoSaida_LostFocus()
    MensStatusBar ""
    If Len(TxtTipoMovimentoSaida) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimentoSaida: Mascara: TxtTipoMovimentoSaida = MascRet
        DescricaoTipoMovimentoSaida
    End If
    TxtTipoMovimentoSaida.BackColor = &H80000005
End Sub
Private Sub DescricaoTipoMovimentoSaida()
    If TxtTipoMovimentoSaida = "" Then LblTipoMovimentoSaidaDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoMovimentoSaida + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Nome = TblCons("Nome")
        LblTipoMovimentoSaidaDescricao.Caption = Nome
    Else
        LblTipoMovimentoSaidaDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtTipoMovimentoSaida <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtTipoMovimentoSaida.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub

Private Sub TxtTipoMovimentoEntrada_GotFocus()
    MensStatusBar "[F1]-Grid"
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimentoEntrada.SelStart = 0
    TxtTipoMovimentoEntrada.SelLength = Len(TxtTipoMovimentoEntrada)
    TxtTipoMovimentoEntrada.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimentoEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimentoEntrada = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimentoEntrada
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoMovimentoEntrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtTipoMovimentoEntrada_LostFocus()
    MensStatusBar ""
    If Len(TxtTipoMovimentoEntrada) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimentoEntrada: Mascara: TxtTipoMovimentoEntrada = MascRet
        DescricaoTipoMovimentoEntrada
    End If
    TxtTipoMovimentoEntrada.BackColor = &H80000005
End Sub
Private Sub DescricaoTipoMovimentoEntrada()
    If TxtTipoMovimentoEntrada = "" Then LblTipoMovimentoEntradaDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoMovimentoEntrada + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Nome = TblCons("Nome")
        LblTipoMovimentoEntradaDescricao.Caption = Nome
    Else
        LblTipoMovimentoEntradaDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtTipoMovimentoEntrada <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtTipoMovimentoEntrada.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub


