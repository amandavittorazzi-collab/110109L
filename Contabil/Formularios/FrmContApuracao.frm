VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContApuracao 
   Caption         =   "Cadastro de Lançamentos de Apuração Conta Resultado"
   ClientHeight    =   6480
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
   Icon            =   "FrmContApuracao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6480
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6045
      Left            =   60
      TabIndex        =   0
      Top             =   390
      Width           =   11355
      Begin VB.Frame FraApuracaoPrincipal 
         Caption         =   "FraApuracaoPrincipal"
         Height          =   3105
         Left            =   390
         TabIndex        =   4
         Top             =   1260
         Width           =   10500
         Begin VB.Frame FraApuracao 
            Caption         =   "FraApuracao"
            Height          =   2800
            Left            =   100
            TabIndex        =   5
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollApuracao 
               Height          =   255
               LargeChange     =   1100
               Left            =   2130
               Max             =   6010
               Min             =   60
               SmallChange     =   600
               TabIndex        =   9
               Top             =   2340
               Value           =   100
               Width           =   7995
            End
            Begin VB.Frame FraApuracaoBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   6
               Top             =   2300
               Width           =   950
               Begin Threed.SSCommand CmdApuracao 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   7
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmContApuracao.frx":030A
               End
               Begin Threed.SSCommand CmdApuracao 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   8
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmContApuracao.frx":0624
               End
            End
            Begin VB.Frame FraApuracaoBase 
               Caption         =   "FraApuracaoBase"
               Height          =   2100
               Left            =   500
               TabIndex        =   16
               Top             =   120
               Width           =   9600
               Begin VB.Frame FraApuracaoNavega 
                  Caption         =   "FraApuracaoNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   18
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridApuracao 
                     Bindings        =   "FrmContApuracao.frx":077E
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   10
                     Top             =   250
                     Width           =   13200
                     _ExtentX        =   23283
                     _ExtentY        =   2514
                     _Version        =   393216
                     AllowUpdate     =   0   'False
                     BackColor       =   -2147483633
                     BorderStyle     =   0
                     HeadLines       =   1
                     RowHeight       =   15
                     FormatLocked    =   -1  'True
                     BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ColumnCount     =   2
                     BeginProperty Column00 
                        DataField       =   "ContraPartida"
                        Caption         =   "Contra Partida"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   0
                           Format          =   ""
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   0
                        EndProperty
                     EndProperty
                     BeginProperty Column01 
                        DataField       =   "Descricao"
                        Caption         =   "Descricão"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   0
                           Format          =   ""
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   0
                        EndProperty
                     EndProperty
                     SplitCount      =   1
                     BeginProperty Split0 
                        ScrollBars      =   0
                        BeginProperty Column00 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1305,071
                        EndProperty
                        BeginProperty Column01 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   4995,213
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraApuracaoDados 
                  Caption         =   "                                                                                           FraApuracaoDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   17
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridApuracao 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     Locked          =   -1  'True
                     TabIndex        =   12
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridApuracao 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   11
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdApuracaoFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmContApuracao.frx":0796
               Style           =   1  'Graphical
               TabIndex        =   19
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdApuracaoPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmContApuracao.frx":1060
               Style           =   1  'Graphical
               TabIndex        =   20
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdApuracaoNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmContApuracao.frx":192A
               Style           =   1  'Graphical
               TabIndex        =   21
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdApuracaoLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmContApuracao.frx":21F4
               Style           =   1  'Graphical
               TabIndex        =   22
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
         End
      End
      Begin VB.TextBox TxtClassificacao 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1710
         MaxLength       =   13
         TabIndex        =   2
         Top             =   300
         Width           =   1300
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   14
         Top             =   5130
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10740
         Top             =   4560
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
               Picture         =   "FrmContApuracao.frx":2ABE
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContApuracao.frx":2DDA
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContApuracao.frx":30F6
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContApuracao.frx":3412
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContApuracao.frx":3CEE
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContApuracao.frx":400A
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContApuracao.frx":445E
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContApuracao.frx":48B2
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContApuracao.frx":4BCE
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10000
         TabIndex        =   13
         ToolTipText     =   "EFETIVAR"
         Top             =   4500
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   952
         _StockProps     =   78
         Picture         =   "FrmContApuracao.frx":4EE8
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Classificação :"
         Height          =   210
         Left            =   495
         TabIndex        =   1
         Top             =   300
         Width           =   1065
      End
      Begin VB.Label LblClassificacaoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3000
         TabIndex        =   3
         Top             =   300
         Width           =   5835
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   15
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
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmContApuracao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblContPlano As Recordset
Dim TblContPlanoAux As Recordset
Dim Codigo As String
'********************* APURACAO ****************************
Dim TabelaCriada As Boolean
Dim WithEvents TblGridContApuracao As Recordset
Attribute TblGridContApuracao.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    On Error Resume Next
    '********************* APURACAO ***********************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContApuracaoTmp "
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContApuracaoTmp  AS SELECT * FROM ContApuracao WHERE 1=2"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    
    
    '********************* APURACAO ***********************
    Set TblGridContApuracao = New Recordset
    '******************************************************
    TabNavegacao.Tab = 0
    '******************************************************
    On Error GoTo 0
    PosicionarGrid
    Me.Show
    Ativa_Botao
    Desativa_Campos
    Limpa_Campos
    TxtClassificacao.BackColor = &H80000016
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
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtClassificacao.Enabled = True
    FraApuracaoPrincipal.Enabled = True
    CmdOkEfetivar.Visible = True
End Sub
Private Sub Desativa_Campos()
    TxtClassificacao.Enabled = False
    FraApuracaoPrincipal.Enabled = False
    CmdOkEfetivar.Visible = False
End Sub
Private Sub Ler_Tabela()
    '******************************************************
    '******************************************************
    '******************************************************
    On Error GoTo 0
    TabelaCriada = False
    CriarTabelaTmp
    DisplayApuracao
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = True Then Exit Sub
    TabelaCriada = True
    Titulo = Me.Caption
    '********************* APURACAO ***********************
    Me.Caption = Titulo + "              >>>>>  Selecionando ContApuracao ..."
    On Error GoTo CriaContApuracaoTmp
    SQL = "SELECT 1 FROM  " + "T" + UsuarioCodigo + "_ContApuracaoTmp"
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    On Error GoTo 0
    GoTo ContApuracaoTmp:
CriaContApuracaoTmp:
    '******************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContApuracaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContApuracaoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContApuracao " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Classificacao = " + MSqlStr(TxtClassificacao) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    Resume ContApuracaoTmp:
    '******************************************************
ContApuracaoTmp:
    '******************************************************
    On Error GoTo 0
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContApuracaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContApuracaoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContApuracao " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Classificacao =" + MSqlStr(TxtClassificacao) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    DisplayApuracao
    '******************************************************
    Me.Caption = Titulo
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    '********************* APURACAO ***********************
    SQL = "DELETE ContApuracao WHERE Classificacao =" + MSqlStr(TxtClassificacao)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    SQL = "INSERT INTO ContApuracao "
    SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_ContApuracaoTmp WHERE Classificacao =" + MSqlStr(TxtClassificacao)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Limpa_Campos()
    '********************* APURACAO ***********************
    For A = 0 To 1
        TxtGridApuracao(A) = ""
    Next A
    '******************************************************
    On Error Resume Next
    TblGridContApuracao.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContApuracao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridApuracao.DataSource = TblGridContApuracao
    '******************************************************
    TxtClassificacao = ""
    LblClassificacaoDescricao.Caption = ""
    FocoPoint = False
    TxtClassificacao.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtClassificacao = "" Then TxtClassificacao.SetFocus: Exit Sub
    Gravar.Enabled = True
    Gravar.SetFocus
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtClassificacao.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtClassificacao.SetFocus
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
        OptEspecie.Visible = True
        Navega.Visible = True
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContApuracao.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Tabalela de Comissões por Redutor"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContPlano.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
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
    TxtClassificacao.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtClassificacao_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtClassificacao.SelStart = 0
    TxtClassificacao.SelLength = Len(TxtClassificacao)
    TxtClassificacao.BackColor = &H80000016
End Sub
Private Sub TxtClassificacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtClassificacao = ""
        FocoPoint = True
        Set Foco = Me.TxtClassificacao
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtClassificacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdApuracao(0).SetFocus
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtClassificacao_LostFocus()
    '******************************************************
    TxtClassificacao.BackColor = &H80000005
    MensStatusBar ""
    '******************************************************
    If TxtClassificacao = "" Then Exit Sub
    MascTip = "#####-#": MascCpo = Right(TxtClassificacao, 7): Mascara
    SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Redutor = " + MSqlStr(MascRet)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtClassificacao = TblCons("Classificacao")
    End If
    Set TblCons = Nothing
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtClassificacao)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblClassificacaoDescricao.Caption = TblCons("Descricao") + "       CLASSIFICAÇÃO:" + TblCons("Redutor")
        If TblCons("Elementar") <> "E" Then
                MsgBox "Não é Conta Elementar", vbInformation, "Atenção"
                Set TblCons = Nothing
                TxtClassificacao = ""
                LblClassificacaoDescricao.Caption = ""
                TxtClassificacao.SetFocus
                Exit Sub
        End If
        CriarTabelaTmp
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
            TxtClassificacao = ""
            TxtClassificacao.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    Botao_Gravar
End Sub
Private Sub PosicionarGrid()
    '********************* APURACAO ***********************
    PosL = 400
    ScrollApuracao.Min = 0
    ScrollApuracao.Value = 0
    ScrollApuracao.Max = 0
    For A = 0 To 1
        TxtGridApuracao(A).Alignment = DBGridApuracao.Columns(A).Alignment
        TxtGridApuracao(A).Top = 0
        TxtGridApuracao(A).Left = PosL
        TxtGridApuracao(A).Width = DBGridApuracao.Columns(A).Width
        ScrollApuracao.Max = ScrollApuracao.Max + DBGridApuracao.Columns(A).Width
        PosL = PosL + DBGridApuracao.Columns(A).Width
    Next A
    '******************************************************
    FraApuracaoPrincipal.Caption = ""
    FraApuracao.Caption = ""
    FraApuracaoBase.Caption = ""
    FraApuracaoNavega.Caption = ""
    FraApuracaoDados.Caption = ""
    FraApuracaoBase.BorderStyle = 0
    FraApuracaoNavega.BorderStyle = 0
    FraApuracaoDados.BorderStyle = 0
    FraApuracaoBotao.BorderStyle = 0
    '******************************************************
    DBGridApuracao.Left = 100
    DBGridApuracao.Top = 50
    DBGridApuracao.Height = 1420
    DBGridApuracao.Width = DBGridApuracao.Width
    '******************************************************
    FraApuracao.Left = 100
    FraApuracao.Top = 150
    FraApuracao.Height = 2800
    FraApuracao.Width = 10300
    '******************************************************
    FraApuracaoBase.Left = 500
    FraApuracaoBase.Top = 120
    FraApuracaoBase.Height = 2100
    FraApuracaoBase.Width = 9600
    '******************************************************
    FraApuracaoNavega.Left = 0
    FraApuracaoNavega.Top = 0
    FraApuracaoNavega.Height = 1500
    FraApuracaoNavega.Width = DBGridApuracao.Width + 100
    '******************************************************
    FraApuracaoDados.Left = 0
    FraApuracaoDados.Top = 1500
    FraApuracaoDados.Height = 500
    FraApuracaoDados.Width = DBGridApuracao.Width + 100
    '******************************************************
    FraApuracaoBotao.Left = 1000
    FraApuracaoBotao.Top = 2300
    FraApuracaoBotao.Height = 400
    FraApuracaoBotao.Width = 950
    '******************************************************
    CmdApuracaoFirst.Left = 100
    CmdApuracaoFirst.Top = 500
    CmdApuracaoFirst.Height = 300
    CmdApuracaoFirst.Width = 300
    '******************************************************
    CmdApuracaoPrevious.Left = 100
    CmdApuracaoPrevious.Top = 800
    CmdApuracaoPrevious.Height = 300
    CmdApuracaoPrevious.Width = 300
    '******************************************************
    CmdApuracaoNext.Left = 100
    CmdApuracaoNext.Top = 1100
    CmdApuracaoNext.Height = 300
    CmdApuracaoNext.Width = 300
    '******************************************************
    CmdApuracaoLast.Left = 100
    CmdApuracaoLast.Top = 1400
    CmdApuracaoLast.Height = 300
    CmdApuracaoLast.Width = 300
    '******************************************************
    '******************************************************
    '******************************************************
End Sub
Private Sub ScrollApuracao_Change()
    '********************* APURACAO ***********************
    FraApuracaoNavega.Left = -ScrollApuracao.Value
    FraApuracaoDados.Left = -ScrollApuracao.Value
End Sub
'***********************************************************
'********************* APURACAO ****************************
'***********************************************************
Private Sub CmdApuracao_GotFocus(Index As Integer)
    ScrollApuracao.Value = 0
    FraApuracaoNavega.Left = 0
End Sub
Private Sub CmdApuracao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdApuracao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdApuracao(Index).SetFocus
End Sub
Private Sub CmdApuracao_Click(Index As Integer)
    If TxtGridApuracao(0) = "" Then
        TxtGridApuracao(0).SetFocus
        Exit Sub
    End If
    '********************** GRAVAR ************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContApuracaoTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "ContraPartida = " + AspTip + TxtGridApuracao(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContApuracaoTmp (" + Chr(13)
        SQL = SQL + "Classificacao" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "ContraPartida" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtClassificacao) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridApuracao(0) + AspTip + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '******************************************************
    DisplayApuracao
    '******************************************************
    For A = 0 To 1
        TxtGridApuracao(A) = ""
    Next A
    TxtGridApuracao(0).SetFocus
End Sub
Private Sub DisplayApuracao()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContApuracaoTmp.ContraPartida As " + DBGridApuracao.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " ContPlano.Descricao As " + DBGridApuracao.Columns(1).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " " + "T" + UsuarioCodigo + "_" + "ContApuracaoTmp ContApuracaoTmp" + " ," + Chr(13)
    SQL = SQL + " ContPlano"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContApuracaoTmp.ContraPartida = ContPlano.Classificacao " + Chr(13)
    SQL = SQL + " ORDER BY ContApuracaoTmp.ContraPartida"
    '******************************************************
    TblGridContApuracao.Close
    TblGridContApuracao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridApuracao.DataSource = TblGridContApuracao
    If Not (TblGridContApuracao.EOF) Then TblGridContApuracao.MoveLast
End Sub
Private Sub CmdApuracaoFirst_Click()
    If Not (TblGridContApuracao.EOF) Then TblGridContApuracao.MoveFirst
    CmdApuracaoFirst.SetFocus
End Sub
Private Sub CmdApuracaoPrevious_Click()
    If Not TblGridContApuracao.BOF Then TblGridContApuracao.MovePrevious
    If DBGridApuracao.Row < 0 Then TblGridContApuracao.MoveFirst
    CmdApuracaoPrevious.SetFocus
End Sub
Private Sub CmdApuracaoNext_Click()
    If Not TblGridContApuracao.EOF Then TblGridContApuracao.MoveNext
    If DBGridApuracao.Row < 0 Then TblGridContApuracao.MoveLast
    CmdApuracaoNext.SetFocus
End Sub
Private Sub CmdApuracaoLast_Click()
    If Not (TblGridContApuracao.EOF) Then TblGridContApuracao.MoveLast
    CmdApuracaoLast.SetFocus
End Sub
Private Sub DBGridApuracao_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 1
        TxtGridApuracao(A) = DBGridApuracao.Columns(A)
    Next A
End Sub
Private Sub TxtGridApuracao_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    TxtGridApuracao(Index).SelStart = 0
    TxtGridApuracao(Index).SelLength = Len(TxtGridApuracao(Index))
    TxtGridApuracao(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridApuracao(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollApuracao.Value = ScrollPosicao
    FraApuracaoNavega.Left = -ScrollApuracao.Value
End Sub
Private Sub TxtGridApuracao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridApuracao(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridApuracao(Index)
            FrmGridContPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridApuracao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 Then
            CmdApuracao(0).SetFocus
        Else
            If Index = 0 Then TxtGridApuracao(2).SetFocus: Exit Sub
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridApuracao_LostFocus(Index As Integer)
    Dim Masc(2) As String
    Masc(0) = ""                        'ContraPartida
    Masc(1) = ""                        'Nome
    TxtGridApuracao(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridApuracao(0) = "" And FocoPoint = False Then
        For A = 0 To 1
            TxtGridApuracao(A) = ""
        Next A
        On Error Resume Next
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
    If Len(TxtGridApuracao(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridApuracao(Index): Mascara: TxtGridApuracao(Index) = MascRet
        End If
        If Index = 0 Then
            If Len(TxtGridApuracao(Index)) <= 7 Then
                Cpo = TxtGridApuracao(Index)
                MascTip = "#####-#": MascCpo = Right(TxtGridApuracao(Index), 7): Mascara
                SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Redutor = " + MSqlStr(MascRet)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    TxtGridApuracao(Index) = TblCons("Classificacao")
                Else
                    TxtGridApuracao(Index) = Cpo
                End If
                Set TblCons = Nothing
            End If
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContApuracaoTmp.ContraPartida As " + DBGridApuracao.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " ContPlano.Descricao As " + DBGridApuracao.Columns(1).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " " + "T" + UsuarioCodigo + "_" + "ContApuracaoTmp" + " ContApuracaoTmp ," + Chr(13)
            SQL = SQL + " ContPlano"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " ContApuracaoTmp.ContraPartida = ContPlano.Classificacao " + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " ContApuracaoTmp.ContraPartida = " + AspTip + TxtGridApuracao(0) + AspTip
             Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 1
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridApuracao(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridApuracao(A): Mascara: TxtGridApuracao(A) = MascRet
                        End If
                    Else
                        TxtGridApuracao(A) = ""
                    End If
                Next A
                Set TblCons = Nothing
            End If
        End If
        If Index = 0 Then
            If TxtGridApuracao(Index) = TxtClassificacao Then
                MsgBox "Não pode ser a mesma conta", vbInformation, "Atenção"
                TxtGridApuracao(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
            SQL = "SELECT * FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " ContPlano.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Classificacao = " + AspTip + TxtGridApuracao(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Não Cadastrado", vbInformation, "Atenção"
                TxtGridApuracao(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                TxtGridApuracao(Index + 1) = TblCons("Descricao")
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    On Error Resume Next
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContApuracaoTmp "
    AbreTabela.SqlSELECT (SQL)
End Sub
