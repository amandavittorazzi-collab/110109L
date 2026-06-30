VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadCCusto 
   Caption         =   "Cadastro de Centro de Custos"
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
   Icon            =   "FrmCadCCusto.frx":0000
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
      Begin VB.CheckBox ChkMascara 
         Caption         =   "Usar Mascara na Referência"
         Height          =   225
         Left            =   5400
         TabIndex        =   27
         Top             =   1830
         Value           =   1  'Checked
         Width           =   3945
      End
      Begin VB.TextBox TxtLider 
         Height          =   285
         Left            =   2295
         MaxLength       =   30
         TabIndex        =   14
         Top             =   2100
         Width           =   3600
      End
      Begin VB.TextBox TxtTipoMovimento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2300
         MaxLength       =   3
         TabIndex        =   9
         Top             =   1500
         Width           =   580
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2300
         MaxLength       =   5
         TabIndex        =   2
         Top             =   600
         Width           =   600
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   2300
         MaxLength       =   30
         TabIndex        =   4
         Top             =   900
         Width           =   3600
      End
      Begin VB.TextBox TxtGrupo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2300
         MaxLength       =   3
         TabIndex        =   6
         Top             =   1200
         Width           =   580
      End
      Begin VB.TextBox TxtReferencia 
         Height          =   285
         Left            =   2300
         MaxLength       =   20
         TabIndex        =   12
         Top             =   1800
         Width           =   2610
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   15
         Top             =   5130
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
         TabIndex        =   16
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadCCusto.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   17
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadCCusto.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   18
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
         TabIndex        =   19
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadCCusto.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   20
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadCCusto.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   21
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadCCusto.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   22
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptGrupo 
         Caption         =   "Grupo"
         Height          =   195
         Left            =   7360
         TabIndex        =   23
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   60
         Top             =   5670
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
         Left            =   10710
         Top             =   5490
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
               Picture         =   "FrmCadCCusto.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadCCusto.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadCCusto.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadCCusto.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadCCusto.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadCCusto.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadCCusto.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadCCusto.frx":43E0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "EXEMPLOS DE CENTROS DE CUSTOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000013&
         Height          =   225
         Left            =   6120
         TabIndex        =   26
         Top             =   2160
         Width           =   4995
      End
      Begin VB.Label LblExemplo 
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2595
         Left            =   6120
         TabIndex        =   25
         Top             =   2370
         Width           =   4995
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Lider/Responsável :"
         Height          =   210
         Left            =   180
         TabIndex        =   13
         Top             =   2100
         Width           =   1440
      End
      Begin VB.Label LblTipoMovimento 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Mov.Padrão Saídas :"
         Height          =   210
         Left            =   180
         TabIndex        =   8
         Top             =   1500
         Width           =   1830
      End
      Begin VB.Label LblTipoMovimentoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2895
         TabIndex        =   10
         Top             =   1500
         Width           =   6705
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   180
         TabIndex        =   1
         Top             =   600
         Width           =   585
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   180
         TabIndex        =   3
         Top             =   900
         Width           =   495
      End
      Begin VB.Label LblGrupo 
         AutoSize        =   -1  'True
         Caption         =   "&Grupo :"
         Height          =   210
         Left            =   180
         TabIndex        =   5
         Top             =   1200
         Width           =   540
      End
      Begin VB.Label LblGrupoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2895
         TabIndex        =   7
         Top             =   1200
         Width           =   5895
      End
      Begin VB.Label LblReferencia 
         AutoSize        =   -1  'True
         Caption         =   "&Referência :"
         Height          =   210
         Left            =   180
         TabIndex        =   11
         Top             =   1800
         Width           =   885
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   24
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
Attribute VB_Name = "FrmCadCCusto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblCadCCusto As Recordset
Dim TblCadCCustoAux As Recordset
Dim Codigo As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    Ms = "CODIGO NOME                          GRUPO REFERENCIA" + vbCrLf
    Ms = Ms + "00001  PRESIDENCIA                   000   00.00" + vbCrLf
    Ms = Ms + "00002  DIRETORIA ADMINISTRATIVA      000   00.00.01" + vbCrLf
    Ms = Ms + "00003  TRANSPORTE                    000   00.00.01.01" + vbCrLf
    Ms = Ms + "00004  TOYOTA HILUX                  000   00.00.01.01.001" + vbCrLf
    Ms = Ms + "00005  PAJERO                        000   00.00.01.01.002" + vbCrLf
    Ms = Ms + "00006  BMW                           000   00.00.01.01.003" + vbCrLf
    Ms = Ms + "00007  DIRETORIA COMERCIAL           000   00.01" + vbCrLf
    Ms = Ms + "00008  COMPRAS - CENTRAL             000   00.01.01" + vbCrLf
    Ms = Ms + "00033  EMPRESA 01                    001   01.01" + vbCrLf
    Ms = Ms + "00034  GERENCIA - EMPRESA 01         001   01.01.01" + vbCrLf
    Ms = Ms + "00035  TRANSPORTES - EMPRESA 01      001   01.01.01.01" + vbCrLf
    Ms = Ms + "00036  F-4000                        001   01.01.01.01.001" + vbCrLf
    Ms = Ms + "00037  DEPOSITO - EMPRESA 01         001   01.01.02" + vbCrLf
    Ms = Ms + "00038  TESOURARIA - EMPRESA 01       001   01.01.03" + vbCrLf
    Ms = Ms + "00081  CONSTRUÇÃO DA LOJA ......     094   94.01" + vbCrLf
    Ms = Ms + "00082  REFORMA DO .......            094   94.02" + vbCrLf
    Ms = Ms + "00083  IMOBILIZADOS                  094   94.03" + vbCrLf
    Ms = Ms + "00084  CAMPANHA A                    000   95.04"
    LblExemplo = Ms
    If RegistroExiste("CadCCustoGrupo", "Codigo", "000") = False Then SQL = " INSERT INTO CadCCustoGrupo(Codigo,Nome) VALUES ('000','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadCCustoGrupo", "Codigo", "001") = False Then SQL = " INSERT INTO CadCCustoGrupo(Codigo,Nome) VALUES ('001','DIRETORIA')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadCCustoGrupo", "Codigo", "002") = False Then SQL = " INSERT INTO CadCCustoGrupo(Codigo,Nome) VALUES ('002','ADMINISTRATIVA')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadCCustoGrupo", "Codigo", "003") = False Then SQL = " INSERT INTO CadCCustoGrupo(Codigo,Nome) VALUES ('003','COMERCIAL')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadCCustoGrupo", "Codigo", "004") = False Then SQL = " INSERT INTO CadCCustoGrupo(Codigo,Nome) VALUES ('004','TRANSPORTES')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadCCustoGrupo", "Codigo", "005") = False Then SQL = " INSERT INTO CadCCustoGrupo(Codigo,Nome) VALUES ('005','ARMAZENAGEM': AbreTabela.SqlSELECT (SQL)"
    If RegistroExiste("CadCCustoGrupo", "Codigo", "006") = False Then SQL = " INSERT INTO CadCCustoGrupo(Codigo,Nome) VALUES ('006','SERVIÇOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadCCustoGrupo", "Codigo", "009") = False Then SQL = " INSERT INTO CadCCustoGrupo(Codigo,Nome) VALUES ('009','OUTROS')": AbreTabela.SqlSELECT (SQL)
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
    Dim Botoes As String
    Dim Forms As String
    Botoes = "07"
    Forms = UCase("CadCCusto")
    Dim Botao(20) As String
    Dim PosBotao(20) As Integer
    Botao(1) = "Inclusão":               PosBotao(1) = 1
    Botao(2) = "Exclusão":               PosBotao(2) = 2
    Botao(3) = "Alteração":              PosBotao(3) = 3
    Botao(4) = "Verificar":              PosBotao(4) = 4
    Botao(5) = "Consultar":              PosBotao(5) = 5
    Botao(6) = "Grid de Consulta":       PosBotao(6) = 6
    Botao(7) = "Listagens":              PosBotao(7) = 7
    '********************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Forms + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + AspTip + Botoes + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuBotao WHERE Programa= " + AspTip + Forms + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + Forms + " ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbExclamation, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '********************************************************************************
    '********************************************************************************
    '********************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Forms + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(Botoes)
            SQL = " INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + AspTip + Forms + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + AspTip + Left(String(Val(Botoes), "X") + Space(20), 20) + AspTip
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + Forms + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '********************************************************************************
    '********************************************************************************
    '********************************************************************************
    SQL = " SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + Forms + AspTip + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(Botoes)
            TlbOpcoes.Buttons(PosBotao(A)).Visible = True
            TlbOpcoes.Buttons(PosBotao(A)).Enabled = True
        Next A
    Else
        For A = 1 To Val(Botoes)
            If Mid(TblCons("BotaoAcesso"), A, 1) <> "X" Then
                TlbOpcoes.Buttons(PosBotao(A)).Visible = False
                TlbOpcoes.Buttons(PosBotao(A)).Enabled = False
            Else
                TlbOpcoes.Buttons(PosBotao(A)).Visible = True
                TlbOpcoes.Buttons(PosBotao(A)).Enabled = True
            End If
        Next A
    End If
    Set TblCons = Nothing
    '********************************************************************************
    '********************************************************************************
    '********************************************************************************
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    '********************************************************************************
    '********************************************************************************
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
    OptGrupo.Visible = False
    OptCodigo.Value = False
    OptGrupo.Value = False
    Limpa_Campos
    Desativa_Campos
    TlbOpcoes.Buttons(9).Enabled = True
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
    TxtGrupo.Enabled = True
    TxtTipoMovimento.Enabled = True
    TxtReferencia.Enabled = True
    TxtLider.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtGrupo.Enabled = False
    TxtTipoMovimento.Enabled = False
    TxtReferencia.Enabled = False
    TxtLider.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadCCusto WHERE Codigo = " + AspTip + TblCadCCusto("Codigo") + AspTip
    Set TblCadCCustoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadCCustoAux("Codigo"))) Then TxtCodigo = Trim(TblCadCCustoAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCadCCustoAux("Nome"))) Then TxtNome = Trim(TblCadCCustoAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblCadCCustoAux("Grupo"))) Then TxtGrupo = Trim(TblCadCCustoAux("Grupo")) Else TxtGrupo = ""
    If Not (IsNull(TblCadCCustoAux("TipoMovimento"))) Then TxtTipoMovimento = Trim(TblCadCCustoAux("TipoMovimento")) Else TxtTipoMovimento = ""
    If Not (IsNull(TblCadCCustoAux("Referencia"))) Then TxtReferencia = Trim(TblCadCCustoAux("Referencia")) Else TxtReferencia = ""
    If Not (IsNull(TblCadCCustoAux("Lider"))) Then TxtLider = Trim(TblCadCCustoAux("Lider")) Else TxtLider = ""
    DescricaoGrupo
    DescricaoTipoMovimento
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
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Grupo": CpoTxt(NCpo) = TxtGrupo: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TxtTipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Referencia": CpoTxt(NCpo) = TxtReferencia: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Lider": CpoTxt(NCpo) = TxtLider: CpoMas(NCpo) = "A30"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE CadCCusto WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '*********************** MULTIUSUARIO ***************************
        Mult = False
10
        SQL = " SELECT * FROM CadCCusto WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "#####": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            CpoTxt(1) = TxtCodigo
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO CadCCusto(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + CpoTmp(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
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
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadCCusto SET " + Chr(13)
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
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtNome = ""
    TxtGrupo = ""
    TxtTipoMovimento = ""
    TxtReferencia = ""
    TxtLider = ""
    LblGrupoDescricao.Caption = ""
    LblTipoMovimentoDescricao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    If TxtGrupo = "" Then TxtGrupo.SetFocus: Exit Sub
    If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: Exit Sub
    If TxtReferencia = "" Then TxtReferencia.SetFocus: Exit Sub
    ' If TxtLider = "" Then TxtLider.SetFocus: Exit Sub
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
        OptGrupo.Visible = True
        Navega.Visible = True
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = " SELECT count(*) FROM CadCCusto"
        Set TblCadCCustoAux = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCadCCustoAux(0)
        SQL = " SELECT * FROM CadCCusto ORDER BY Codigo"
        Set TblCadCCusto = AbreTabela.SqlSELECT(SQL)
        TblCadCCusto.MoveFirst
        Screen.MousePointer = 0
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
        DoEvents
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadCCusto.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CadCCusto"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadCCusto.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CadCCusto WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadCCusto.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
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
    TblCadCCusto.MoveFirst
    Ler_Tabela
    Navega.SelStart = Navega.Min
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
    If TblCadCCusto.BOF Then Exit Sub
    TblCadCCusto.MovePrevious
    If TblCadCCusto.BOF Then Exit Sub
    Ler_Tabela
    On Error Resume Next
    Navega.SelStart = Navega.SelStart - 1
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
    If TblCadCCusto.EOF Then Exit Sub
    TblCadCCusto.MoveNext
    If TblCadCCusto.EOF Then Exit Sub
    Ler_Tabela
    On Error Resume Next
    Navega.SelStart = Navega.SelStart + 1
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
    TblCadCCusto.MoveLast
    Ler_Tabela
    On Error Resume Next
    Navega.SelStart = Navega.Max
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
    Navega.SelStart = TblCadCCusto.AbsolutePosition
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
    TblCadCCusto.MoveFirst
    TblCadCCusto.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM CadCCusto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = " SELECT Codigo FROM CadCCusto ORDER BY Codigo"
    Set TblCadCCusto = AbreTabela.SqlSELECT(SQL)
    TblCadCCusto.MoveFirst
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
Private Sub OptGrupo_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM CadCCusto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = " SELECT Codigo FROM CadCCusto ORDER BY Grupo"
    Set TblCadCCusto = AbreTabela.SqlSELECT(SQL)
    TblCadCCusto.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptGrupo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        For A = 1 To 9999
            SQL = " SELECT Codigo FROM CadCCusto WHERE Codigo = " + MSqlStr(MFormat(A, "#####"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then Exit For
            Set TblCons = Nothing
        Next A
        MascTip = "#####": MascCpo = A: Mascara: TxtCodigo = MascRet
    End If
    Set TblCadCCusto = Nothing
    Screen.MousePointer = 0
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
        FrmGridCadCCusto.Show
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
    MascTip = "#####": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    SQL = " SELECT Codigo FROM CadCCusto WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadCCusto = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadCCusto.EOF) Then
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtGrupo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo.SelStart = 0
    TxtGrupo.SelLength = Len(TxtGrupo)
    TxtGrupo.BackColor = &H80000016
End Sub
Private Sub TxtGrupo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo = ""
        FocoPoint = True
        Set Foco = Me.TxtGrupo
        FrmGridCadCCustoGrupo.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGrupo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo_LostFocus()
    TxtGrupo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo) <> 0 Then
        MascTip = "###": MascCpo = TxtGrupo: Mascara: TxtGrupo = MascRet
        DescricaoGrupo
    End If
End Sub
Private Sub DescricaoGrupo()
    On Error Resume Next
    SQL = " SELECT * FROM CadCCustoGrupo WHERE Codigo = " + AspTip + TxtGrupo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupoDescricao.Caption = TblCons("Nome")
    Else
        LblGrupoDescricao.Caption = ""
        If TxtGrupo <> "" Then
            MsgBox "Grupo Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtGrupo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoMovimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoMovimento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTipoMovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DescricaoTipoMovimento
    End If
End Sub
Private Sub DescricaoTipoMovimento()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoMovimentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoMovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            MsgBox "Tipo Movimento Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtReferencia_GotFocus()
    If TxtCodigo <> "" And TxtReferencia = "" Then TxtReferencia = TxtCodigo
    TxtReferencia.SelStart = 0
    TxtReferencia.SelLength = Len(TxtReferencia)
    TxtReferencia.BackColor = &H80000016
End Sub
Private Sub TxtReferencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtReferencia_KeyPress(KeyAscii As Integer)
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
Private Sub TxtReferencia_LostFocus()
    TxtReferencia.BackColor = &H80000005
    If TxtCodigo = "" Then Exit Sub
    If ChkMascara.Value = 1 Then
        Okk = True
        Tam = Len(TxtReferencia)
        If Not (Tam = 2 Or Tam = 5 Or Tam = 8 Or Tam = 11 Or Tam = 15) Then
            MsgBox "Formato Inválido da Referência - USE XX.XX.XX.XX.XXX", vbExclamation, "Atenção !!!"
            TxtReferencia.SetFocus
            Exit Sub
        End If
        If Tam > 3 Then
            If Mid(TxtReferencia, 3, 1) <> "." Then Okk = False
            If Tam > 6 Then
                If Mid(TxtReferencia, 6, 1) <> "." Then Okk = False
                If Tam > 9 Then
                    If Mid(TxtReferencia, 9, 1) <> "." Then Okk = False
                    If Tam > 12 Then
                        If Mid(TxtReferencia, 12, 1) <> "." Then Okk = False
                    End If
                End If
            End If
        End If
        If Okk = False Then
            MsgBox "Formato Inválido da Referência - USE XX.XX.XX.XX.XXX", vbExclamation, "Atenção !!!"
            TxtReferencia.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtLider_GotFocus()
    TxtLider.SelStart = 0
    TxtLider.SelLength = Len(TxtLider)
    TxtLider.BackColor = &H80000016
End Sub
Private Sub TxtLider_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLider_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLider_LostFocus()
    TxtLider.BackColor = &H80000005
    If TxtLider <> "" Then
        DescricaoLider
    End If
End Sub
Private Sub DescricaoLider()
    On Error Resume Next
    SQL = " SELECT * FROM MnuUsuario WHERE USUARIO = " + AspTip + TxtLider + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Usuário Não Cadastrado", vbExclamation, "Atenção !!!"
        TxtLider.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
End Sub
