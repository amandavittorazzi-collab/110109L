VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadBancoCf 
   Caption         =   "Cadastro de Contas Financeiras"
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
   Icon            =   "FrmCadBancoCf.frx":0000
   LinkTopic       =   "Form1"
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
      Begin VB.Frame Frame2 
         Height          =   495
         Left            =   3780
         TabIndex        =   5
         Top             =   1320
         Width           =   4695
         Begin VB.OptionButton OptDespesa 
            Caption         =   "Despesa"
            Height          =   225
            Left            =   2790
            TabIndex        =   7
            Top             =   180
            Width           =   1005
         End
         Begin VB.OptionButton OptReceita 
            Caption         =   "Receita"
            Height          =   345
            Left            =   390
            TabIndex        =   6
            Top             =   120
            Width           =   1605
         End
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2500
         MaxLength       =   7
         TabIndex        =   2
         Top             =   1470
         Width           =   907
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   2490
         MaxLength       =   30
         TabIndex        =   4
         Top             =   1890
         Width           =   3575
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   8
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
         TabIndex        =   9
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadBancoCf.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   10
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadBancoCf.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   11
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
         TabIndex        =   12
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadBancoCf.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   13
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadBancoCf.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   14
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadBancoCf.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   15
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   16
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
               Picture         =   "FrmCadBancoCf.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBancoCf.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBancoCf.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBancoCf.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBancoCf.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBancoCf.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBancoCf.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBancoCf.frx":43E0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   195
         Left            =   1200
         TabIndex        =   1
         Top             =   1500
         Width           =   585
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   195
         Left            =   1230
         TabIndex        =   3
         Top             =   1950
         Width           =   510
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   17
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
Attribute VB_Name = "FrmCadBancoCf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblCadBancoCf As Recordset
Dim TblCadBancoCFAux As Recordset
Dim Codigo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    ' ConverteIntegrado
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Contas Financeiras"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Contas Financeiras"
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
    OptReceita.Enabled = True
    OptDespesa.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    OptReceita.Enabled = False
    OptDespesa.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadBancoCF WHERE Codigo = " + AspTip + TblCadBancoCf("Codigo") + AspTip
    Set TblCadBancoCFAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadBancoCFAux("Codigo"))) Then TxtCodigo = TblCadBancoCFAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadBancoCFAux("Nome"))) Then TxtNome = TblCadBancoCFAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCadBancoCFAux("Grupo"))) Then
        If TblCadBancoCFAux("Grupo") = "R" Then OptReceita.Value = True
        If TblCadBancoCFAux("Grupo") = "D" Then OptDespesa.Value = True
    End If
    Codigo = TxtCodigo
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    If Opcao = "I" Then
        '***************************************** MULTIUSUARIO *****************************************************************
        On Error GoTo 10
        IncOk = 0
10
        SQL = " SELECT * FROM CadBancoCF WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "#######": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            IncOk = 1
            GoTo 10
        End If
        Set TblCons = Nothing
        ItemOk = 0
        SQL = " INSERT INTO CadBancoCF("
        If TxtCodigo <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Codigo"
            ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Nome"
            ItemOk = 1
        End If
        If OptReceita.Value = True Or OptDespesa.Value = True Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + "Grupo"
            ItemOk = 1
        End If
        SQL = SQL + ") "
        SQL = SQL + " VALUES( "
        ItemOk = 0
        If TxtCodigo <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + MSqlStr(TxtCodigo): ItemOk = 1
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + TxtNome + AspTip: ItemOk = 1
        End If
        If OptReceita.Value = True Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + "R" + AspTip: ItemOk = 1
        End If
        If OptDespesa.Value = True Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            SQL = SQL + AspTip + "D" + AspTip: ItemOk = 1
        End If
        SQL = SQL + ") "
        AbreTabela.SqlSELECT (SQL)
        '***************************************** MULTIUSUARIO *****************************************************************
        If IncOk = 1 Then
            MsgBox "Código Mudado ...", vbExclamation, "Atenção !!!"
        End If
        On Error GoTo 0
    End If
    If Opcao = "E" Then
        SQL = " DELETE FROM CadBancoCF WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
    End If
    If Opcao = "A" Or Opcao = "C" Then
        SQL = "UPDATE CadBancoCF SET "
        ItemOk = 0
        If TxtCodigo <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            ItemOk = 1
            SQL = SQL + "Codigo = " + MSqlStr(TxtCodigo)
        End If
        If TxtNome <> "" Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            ItemOk = 1
            SQL = SQL + "Nome = " + AspTip + TxtNome + AspTip
        End If
        If OptReceita.Value = True Or OptDespesa.Value = True Then
            If ItemOk <> 0 Then SQL = SQL + ", "
            ItemOk = 1
            If OptReceita.Value = True Then SQL = SQL + "Grupo = " + AspTip + "R" + AspTip
            If OptDespesa.Value = True Then SQL = SQL + "Grupo = " + AspTip + "D" + AspTip
        End If
        SQL = SQL + " WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        On Error GoTo 1000
        On Error GoTo 0
    End If
    Screen.MousePointer = 0
    Exit Sub
1000
    Screen.MousePointer = 0
    Erro = Err.Description
    If Err.Number = -2147467259 Then
        Cpo1 = InStr(Erro, ".") + 1
        Cpot = InStr(Cpo1, Erro, "'") - Cpo1
        MsgBox "Campo " + Mid(Erro, Cpo1, Cpot) + " deve conter dados." + Chr(13) + Chr(13) + "Não Gravado  !!!", vbExclamation, "Atenção !!!"
    Else
        MsgBox "Erro: " + CStr(Err.Number) + Chr(13) + "Descrição: " + CStr(Erro), vbExclamation
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtNome = ""
    OptReceita.Value = True
    OptDespesa.Value = False
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    If OptReceita.Value = False And OptDespesa.Value = False Then OptReceita.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub OptDespesa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
End Sub
Private Sub OptReceita_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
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
        On Error Resume Next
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
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = " SELECT Count(*) FROM CadBancoCF"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCons(0)
        SQL = " SELECT Codigo FROM CadBancoCF ORDER BY Codigo"
        Set TblCadBancoCf = AbreTabela.SqlSELECT(SQL)
        TblCadBancoCf.MoveFirst
        Screen.MousePointer = 0
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadBancoCF.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CadBancoCF"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadBancoCf.Show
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
            SQL = " SELECT Codigo FROM CadBancoCF WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadBancoCf = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadBancoCf.EOF) Then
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
    TblCadBancoCf.MoveFirst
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
    If TblCadBancoCf.BOF Then Exit Sub
    TblCadBancoCf.MovePrevious
    If TblCadBancoCf.BOF Then Exit Sub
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
    If TblCadBancoCf.EOF Then Exit Sub
    TblCadBancoCf.MoveNext
    If TblCadBancoCf.EOF Then Exit Sub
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
    TblCadBancoCf.MoveLast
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
    TblCadBancoCf.MoveFirst
    TblCadBancoCf.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CadBancoCF ORDER BY Codigo"
    Set TblCadBancoCf = AbreTabela.SqlSELECT(SQL)
    TblCadBancoCf.MoveFirst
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
    SQL = " SELECT Codigo FROM CadBancoCF ORDER BY Nome"
    Set TblCadBancoCf = AbreTabela.SqlSELECT(SQL)
    TblCadBancoCf.MoveFirst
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
        SQL = " SELECT MAX(CadBancoCF.Codigo) AS  Codigo FROM CadBancoCF"
        Set TblCadBancoCf = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblCadBancoCf("Codigo")) Then
            TxtCodigo = "1"
        Else
            TxtCodigo = CStr(Val(TblCadBancoCf("Codigo")) + 1)
        End If
        MascTip = "#######": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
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
        Set Foco = FrmCadBancoCf.TxtCodigo
        FrmGridCadBancoCf.Show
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If TxtCodigo = "" Then Exit Sub
    MascTip = "#######": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    SQL = " SELECT Codigo FROM CadBancoCF WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadBancoCf = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadBancoCf.EOF) Then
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub ConverteIntegrado()
    Me.Show: DoEvents
    On Error GoTo Erros
    Screen.MousePointer = vbHourglass
    Arquivo.BeginTrans
    Dim CpoTmp(99) As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Tabela = "CadBancoCF"
    Open "F:\Integrado\" + CaminhoOracle + "\Tmp\BancoCF.TXT" For Input As #1
    Titulo = Me.Caption
    NCpo = 0
    While Not (EOF(1))
        Line Input #1, WW
        If Left(WW, 3) = "---" Then GoTo 100
        NCpo = NCpo + 1
        CpoTmp(NCpo) = Trim(Left(WW, 20))
        CpoMas(NCpo) = Trim(Mid(WW, 21))
    Wend
100
    While Not (EOF(1))
        For A = 1 To NCpo
            Line Input #1, CpoTxt(A)
        Next A
        For A = 1 To NCpo
            For B = 1 To Len(CpoTxt(A))
                If Mid(CpoTxt(A), B, 1) = "'" Then Mid(CpoTxt(A), B, 1) = " "
                If Mid(CpoTxt(A), B, 1) = Chr(34) Then Mid(CpoTxt(A), B, 1) = " "
            Next B
        Next A
        For A = 1 To NCpo
            If Len(Trim(CpoTxt(A))) = 0 Then
                CpoTxt(A) = " NULL "
            Else
                CpoTxt(A) = Trim(CpoTxt(A))
            End If
        Next A
        SQL = " INSERT INTO " + Tabela + " (" + Chr(13)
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
        Me.Caption = Titulo + " TIPO : " + CpoTxt(1)
    Wend
    Close #1
    Arquivo.CommitTrans
    Screen.MousePointer = 0
    Me.Caption = Titulo
    Exit Sub
Erros:
    Arquivo.RollbackTrans
    Close #1
    MsgBox "Erro: " + Chr(13) + Err.Description, vbCritical, "Atenção !!!"
    Screen.MousePointer = 0
End Sub
