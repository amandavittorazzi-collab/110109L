VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadClienteTipo 
   Caption         =   "Cadastro de Tipos de Limites de Clientes"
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
   Icon            =   "FrmCadClienteTipo.frx":0000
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
      Begin VB.TextBox TxtCodigo 
         Height          =   285
         Left            =   1470
         MaxLength       =   2
         TabIndex        =   2
         Top             =   1440
         Width           =   420
      End
      Begin VB.TextBox TxtLimite 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1470
         MaxLength       =   16
         TabIndex        =   4
         Top             =   1740
         Width           =   1920
      End
      Begin VB.TextBox TxtFaixainicial 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1470
         MaxLength       =   16
         TabIndex        =   6
         Top             =   2040
         Width           =   1920
      End
      Begin VB.TextBox TxtFaixafinal 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1470
         MaxLength       =   16
         TabIndex        =   8
         Top             =   2340
         Width           =   1920
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   9
         Top             =   5160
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
         TabIndex        =   10
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadClienteTipo.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   11
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadClienteTipo.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   12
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
         TabIndex        =   13
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadClienteTipo.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   14
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadClienteTipo.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   15
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadClienteTipo.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   16
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptLimite 
         Caption         =   "Limite"
         Height          =   195
         Left            =   7360
         TabIndex        =   17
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
               Picture         =   "FrmCadClienteTipo.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadClienteTipo.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadClienteTipo.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadClienteTipo.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadClienteTipo.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadClienteTipo.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadClienteTipo.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadClienteTipo.frx":43E0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Codigo :"
         Height          =   195
         Left            =   300
         TabIndex        =   1
         Top             =   1440
         Width           =   585
      End
      Begin VB.Label LblLimite 
         AutoSize        =   -1  'True
         Caption         =   "&Limite :"
         Height          =   195
         Left            =   300
         TabIndex        =   3
         Top             =   1740
         Width           =   495
      End
      Begin VB.Label LblFaixainicial 
         AutoSize        =   -1  'True
         Caption         =   "&Faixa Inicial :"
         Height          =   195
         Left            =   300
         TabIndex        =   5
         Top             =   2040
         Width           =   915
      End
      Begin VB.Label LblFaixafinal 
         AutoSize        =   -1  'True
         Caption         =   "&Faixa Final :"
         Height          =   195
         Left            =   300
         TabIndex        =   7
         Top             =   2340
         Width           =   840
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   18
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
Attribute VB_Name = "FrmCadClienteTipo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblCadClienteTipo As Recordset
Dim TblCadClienteTipoAux As Recordset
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
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Tipos de Limites de Clientes"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Tipos de Limites de Clientes"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Limpa_Campos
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
    OptLimite.Visible = False
    OptCodigo.Value = False
    OptLimite.Value = False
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
    TxtLimite.Enabled = True
    TxtFaixainicial.Enabled = True
    TxtFaixafinal.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtLimite.Enabled = False
    TxtFaixainicial.Enabled = False
    TxtFaixafinal.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM CadClienteTipo WHERE Codigo = " + AspTip + TblCadClienteTipo("Codigo") + AspTip
    Set TblCadClienteTipoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadClienteTipoAux("Codigo"))) Then TxtCodigo = TblCadClienteTipoAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadClienteTipoAux("Limite"))) Then MascTip = "999999999999#,##": MascCpo = TblCadClienteTipoAux("Limite"): Mascara: TxtLimite = MascRet
    If Not (IsNull(TblCadClienteTipoAux("Faixainicial"))) Then MascTip = "999999999999#,##": MascCpo = TblCadClienteTipoAux("Faixainicial"): Mascara: TxtFaixainicial = MascRet
    If Not (IsNull(TblCadClienteTipoAux("Faixafinal"))) Then MascTip = "999999999999#,##": MascCpo = TblCadClienteTipoAux("Faixafinal"): Mascara: TxtFaixafinal = MascRet
    Codigo = TxtCodigo
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Limite": CpoTxt(NCpo) = TxtLimite: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Faixainicial": CpoTxt(NCpo) = TxtFaixainicial: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Faixafinal": CpoTxt(NCpo) = TxtFaixafinal: CpoMas(NCpo) = "999999999999#.##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM CadClienteTipo WHERE Codigo=" + MSqlStr(TxtCodigo)
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '*********************** MULTIUSUARIO ***************************
        Mult = False
10             SQL = "SELECT * FROM CadClienteTipo WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            Cpo(1) = TxtCodigo
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO CadClienteTipo(" + Chr(13)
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
                    CpoDad = AspTip + Trim(MascRet) + AspTip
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
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadClienteTipo SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + MascRet + AspTip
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
        SQL = SQL + Chr(13) + "WHERE Codigo=" + AspTip + Codigo + AspTip
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtLimite = ""
    TxtFaixainicial = ""
    TxtFaixafinal = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtLimite = "" Then TxtLimite.SetFocus: Exit Sub
    If TxtFaixainicial = "" Then TxtFaixainicial.SetFocus: Exit Sub
    If TxtFaixafinal = "" Then TxtFaixafinal.SetFocus: Exit Sub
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
        OptLimite.Visible = True
        Navega.Visible = True
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadClienteTipo.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CadClienteTipo"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadClienteTipoLim.Show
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
            SQL = "SELECT Codigo FROM CadClienteTipo WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadClienteTipo = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadClienteTipo.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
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
    TblCadClienteTipo.MoveFirst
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
    If TblCadClienteTipo.BOF Then Exit Sub
    TblCadClienteTipo.MovePrevious
    If TblCadClienteTipo.BOF Then Exit Sub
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
    If TblCadClienteTipo.EOF Then Exit Sub
    TblCadClienteTipo.MoveNext
    If TblCadClienteTipo.EOF Then Exit Sub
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
    TblCadClienteTipo.MoveLast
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
    Navega.SelStart = TblCadClienteTipo.AbsolutePosition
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
    TblCadClienteTipo.MoveFirst
    TblCadClienteTipo.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM CadClienteTipo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = "SELECT Codigo FROM CadClienteTipo ORDER BY Codigo"
    Set TblCadClienteTipo = AbreTabela.SqlSELECT(SQL)
    TblCadClienteTipo.MoveFirst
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
Private Sub OptLimite_Click()
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM CadClienteTipo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = "SELECT Codigo FROM CadClienteTipo ORDER BY Limite"
    Set TblCadClienteTipo = AbreTabela.SqlSELECT(SQL)
    TblCadClienteTipo.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptLimite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    If Opcao = "I" Then
        SQL = "SELECT Max(CadClienteTipo.Codigo) AS Codigo FROM CadClienteTipo"
        Set TblCadClienteTipo = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblCadClienteTipo("Codigo")) Then
            TxtCodigo = "1"
        Else
            TxtCodigo = CStr(Val(TblCadClienteTipo("Codigo")) + 1)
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
        FrmGridCadClienteTipoLim.Show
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
    SQL = "SELECT Codigo FROM CadClienteTipo WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadClienteTipo = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadClienteTipo.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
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
            MsgBox "NÃO Cadastrado", vbInformation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtLimite_GotFocus()
    TxtLimite.SelStart = 0
    TxtLimite.SelLength = Len(TxtLimite)
    TxtLimite.BackColor = &H80000016
End Sub
Private Sub TxtLimite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLimite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLimite_LostFocus()
    TxtLimite.BackColor = &H80000005
    If Len(TxtLimite) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtLimite: Mascara: TxtLimite = MascRet
    End If
End Sub
Private Sub TxtFaixainicial_GotFocus()
    TxtFaixainicial.SelStart = 0
    TxtFaixainicial.SelLength = Len(TxtFaixainicial)
    TxtFaixainicial.BackColor = &H80000016
End Sub
Private Sub TxtFaixainicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFaixainicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFaixainicial_LostFocus()
    TxtFaixainicial.BackColor = &H80000005
    If Len(TxtFaixainicial) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtFaixainicial: Mascara: TxtFaixainicial = MascRet
    End If
End Sub
Private Sub TxtFaixafinal_GotFocus()
    TxtFaixafinal.SelStart = 0
    TxtFaixafinal.SelLength = Len(TxtFaixafinal)
    TxtFaixafinal.BackColor = &H80000016
End Sub
Private Sub TxtFaixafinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFaixafinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFaixafinal_LostFocus()
    TxtFaixafinal.BackColor = &H80000005
    If Len(TxtFaixafinal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtFaixafinal: Mascara: TxtFaixafinal = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
