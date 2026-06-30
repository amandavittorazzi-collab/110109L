VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivPisCofinsPauta 
   Appearance      =   0  'Flat
   Caption         =   "Cadastro de Pautas de Pis e Cofins de Produtos"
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
   Icon            =   "FrmLivPisCofinsPauta.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5955
      Left            =   60
      TabIndex        =   0
      Top             =   390
      Width           =   11385
      Begin VB.Frame FraVinculadoPrincipal 
         Caption         =   "FraVinculadoPrincipal"
         Height          =   3105
         Left            =   390
         TabIndex        =   4
         Top             =   1260
         Width           =   10500
         Begin VB.Frame FraVinculado 
            Caption         =   "FraVinculado"
            Height          =   2800
            Left            =   100
            TabIndex        =   5
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollVinculado 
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
            Begin VB.Frame FraVinculadoBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   6
               Top             =   2300
               Width           =   950
               Begin Threed.SSCommand CmdVinculado 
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
                  Picture         =   "FrmLivPisCofinsPauta.frx":08CA
               End
               Begin Threed.SSCommand CmdVinculado 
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
                  Picture         =   "FrmLivPisCofinsPauta.frx":0BE4
               End
            End
            Begin VB.Frame FraVinculadoBase 
               Caption         =   "FraVinculadoBase"
               Height          =   2100
               Left            =   500
               TabIndex        =   10
               Top             =   120
               Width           =   9600
               Begin VB.Frame FraVinculadoNavega 
                  Caption         =   "FraVinculadoNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   11
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridVinculado 
                     Bindings        =   "FrmLivPisCofinsPauta.frx":0D3E
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   12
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
                     ColumnCount     =   3
                     BeginProperty Column00 
                        DataField       =   "Data"
                        Caption         =   "Data"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "dd/MM/yyyy"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   3
                        EndProperty
                     EndProperty
                     BeginProperty Column01 
                        DataField       =   "ValorPis"
                        Caption         =   "Valor Pauta Pis"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,0000"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column02 
                        DataField       =   "ValorCofins"
                        Caption         =   "Valor Pauta Cofins"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,0000"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     SplitCount      =   1
                     BeginProperty Split0 
                        ScrollBars      =   0
                        BeginProperty Column00 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column01 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1500,095
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1500,095
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraVinculadoDados 
                  Caption         =   "                                                                                           FraVinculadoDados"
                  Height          =   500
                  Left            =   210
                  TabIndex        =   13
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridVinculado 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   960
                     TabIndex        =   16
                     ToolTipText     =   "Branqueie e tecle [Enter] para sair"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridVinculado 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   660
                     TabIndex        =   15
                     ToolTipText     =   "Branqueie e tecle [Enter] para sair"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridVinculado 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   14
                     ToolTipText     =   "Branqueie e tecle [Enter] para sair"
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdVinculadoFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivPisCofinsPauta.frx":0D56
               Style           =   1  'Graphical
               TabIndex        =   17
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdVinculadoPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivPisCofinsPauta.frx":1620
               Style           =   1  'Graphical
               TabIndex        =   18
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdVinculadoNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivPisCofinsPauta.frx":1EEA
               Style           =   1  'Graphical
               TabIndex        =   19
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdVinculadoLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivPisCofinsPauta.frx":27B4
               Style           =   1  'Graphical
               TabIndex        =   20
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
         End
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1710
         MaxLength       =   7
         TabIndex        =   2
         Top             =   300
         Width           =   1000
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   22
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
               Picture         =   "FrmLivPisCofinsPauta.frx":307E
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsPauta.frx":339A
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsPauta.frx":36B6
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsPauta.frx":39D2
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsPauta.frx":42AE
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsPauta.frx":45CA
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsPauta.frx":4A1E
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsPauta.frx":4E72
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsPauta.frx":518E
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10650
         TabIndex        =   21
         ToolTipText     =   "EFETIVAR"
         Top             =   4470
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   952
         _StockProps     =   78
         Picture         =   "FrmLivPisCofinsPauta.frx":54A8
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "INFORME OS VALORES DA PAUTA DE SAÍDAS PARA PIS E COFINS NA MENOR UNIDADE DE MOVIMENTO "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Left            =   510
         TabIndex        =   24
         Top             =   870
         Width           =   10215
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   495
         TabIndex        =   1
         Top             =   300
         Width           =   585
      End
      Begin VB.Label LblCodigoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2700
         TabIndex        =   3
         Top             =   300
         Width           =   6135
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   23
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
Attribute VB_Name = "FrmLivPisCofinsPauta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblGridLivPisCofinsPauta As Recordset
Dim TblGridLivPisCofinsPautaAux As Recordset
Dim Codigo As String
'********************* Vinculado ****************************
Dim TabelaCriada As Boolean
Dim WithEvents TblGridLivPisCofinsPautaTmp As Recordset
Attribute TblGridLivPisCofinsPautaTmp.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    
    '****************************************************************************************************************************
    '********************************************* LIVPISCOFINSPAUTATMP *********************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivPisCofinsPautaTmp"
    IndiceTmp = "Produto,Data"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '********************* Vinculado ***********************
    Set TblGridLivPisCofinsPauta = New Recordset
    '******************************************************
    PosicionarGrid
    Me.Show
    Ativa_Botao
    Desativa_Campos
    Limpa_Campos
    TxtCodigo.BackColor = &H80000016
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
    TxtCodigo.Enabled = True
    FraVinculadoPrincipal.Enabled = True
    CmdOkEfetivar.Visible = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    FraVinculadoPrincipal.Enabled = False
    CmdOkEfetivar.Visible = False
End Sub
Private Sub Ler_Tabela()
    '******************************************************
    '******************************************************
    '******************************************************
    On Error GoTo 0
    TabelaCriada = False
    CriarTabelaTmp
    DisplayVinculado
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = True Then Exit Sub
    TabelaCriada = True
    Titulo = Me.Caption
     '****************************************************************************************************************************
    '********************************************* Vinculado ********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPautaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivPisCofinsPautaTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  LivPisCofinsPauta " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    DisplayVinculado
    '******************************************************
    Me.Caption = Titulo
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    '********************* Vinculado ***********************
    SQL = "DELETE LivPisCofinsPauta WHERE Codigo =" + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    SQL = "INSERT INTO LivPisCofinsPauta "
    SQL = SQL + " SELECT * FROM  LivPisCofinsPautaTmp WHERE Codigo =" + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Limpa_Campos()
    '********************* Vinculado ***********************
    For A = 0 To 2
        TxtGridVinculado(A) = ""
    Next A
    '******************************************************
    On Error Resume Next
    TblGridLivPisCofinsPauta.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivPisCofinsPauta.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridVinculado.DataSource = TblGridLivPisCofinsPauta
    '******************************************************
    TxtCodigo = ""
    LblCodigoDescricao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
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
        OptEspecie.Visible = True
        Navega.Visible = True
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivPisCofinsPauta.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Tabela de Pautas de Produtos para Pis e Cofins"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivPisCofinsPauta.Show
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
    TxtCodigo.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    MensStatusBar "[F1]-Grid [F5]-Produtos"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF5 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        If KeyCode = vbKeyF5 Then
           FrmGridCadProduto.Show
        Else
           FrmGridLivPisCofinsPauta.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdVinculado(0).SetFocus
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    '******************************************************
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    '******************************************************
    If TxtCodigo = "" Then Exit Sub
    TxtCodigo = MFormat(TxtCodigo, "#####-#")
    '******************************************************
    SQL = "SELECT Codigo,Nome,Unidade FROM CadProduto " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCodigoDescricao.Caption = TblCons("Nome")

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
            TxtCodigo = ""
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    Botao_Gravar
End Sub
Private Sub PosicionarGrid()
    '********************* Vinculado ***********************
    PosL = 400
    ScrollVinculado.Min = 0
    ScrollVinculado.Value = 0
    ScrollVinculado.Max = 0
    For A = 0 To 2
        TxtGridVinculado(A).Alignment = DBGridVinculado.Columns(A).Alignment
        TxtGridVinculado(A).Top = 0
        TxtGridVinculado(A).Left = PosL
        TxtGridVinculado(A).Width = DBGridVinculado.Columns(A).Width
        ScrollVinculado.Max = ScrollVinculado.Max + DBGridVinculado.Columns(A).Width
        PosL = PosL + DBGridVinculado.Columns(A).Width
    Next A
    '******************************************************
    FraVinculadoPrincipal.Caption = ""
    FraVinculado.Caption = ""
    FraVinculadoBase.Caption = ""
    FraVinculadoNavega.Caption = ""
    FraVinculadoDados.Caption = ""
    FraVinculadoBase.BorderStyle = 0
    FraVinculadoNavega.BorderStyle = 0
    FraVinculadoDados.BorderStyle = 0
    FraVinculadoBotao.BorderStyle = 0
    '******************************************************
    DBGridVinculado.Left = 100
    DBGridVinculado.Top = 50
    DBGridVinculado.Height = 1420
    DBGridVinculado.Width = DBGridVinculado.Width
    '******************************************************
    FraVinculado.Left = 100
    FraVinculado.Top = 150
    FraVinculado.Height = 2800
    FraVinculado.Width = 10300
    '******************************************************
    FraVinculadoBase.Left = 500
    FraVinculadoBase.Top = 120
    FraVinculadoBase.Height = 2100
    FraVinculadoBase.Width = 9600
    '******************************************************
    FraVinculadoNavega.Left = 0
    FraVinculadoNavega.Top = 0
    FraVinculadoNavega.Height = 1500
    FraVinculadoNavega.Width = DBGridVinculado.Width + 100
    '******************************************************
    FraVinculadoDados.Left = 0
    FraVinculadoDados.Top = 1500
    FraVinculadoDados.Height = 500
    FraVinculadoDados.Width = DBGridVinculado.Width + 100
    '******************************************************
    FraVinculadoBotao.Left = 1000
    FraVinculadoBotao.Top = 2300
    FraVinculadoBotao.Height = 400
    FraVinculadoBotao.Width = 950
    '******************************************************
    CmdVinculadoFirst.Left = 100
    CmdVinculadoFirst.Top = 500
    CmdVinculadoFirst.Height = 300
    CmdVinculadoFirst.Width = 300
    '******************************************************
    CmdVinculadoPrevious.Left = 100
    CmdVinculadoPrevious.Top = 800
    CmdVinculadoPrevious.Height = 300
    CmdVinculadoPrevious.Width = 300
    '******************************************************
    CmdVinculadoNext.Left = 100
    CmdVinculadoNext.Top = 1100
    CmdVinculadoNext.Height = 300
    CmdVinculadoNext.Width = 300
    '******************************************************
    CmdVinculadoLast.Left = 100
    CmdVinculadoLast.Top = 1400
    CmdVinculadoLast.Height = 300
    CmdVinculadoLast.Width = 300
    '******************************************************
    '******************************************************
    '******************************************************
End Sub
Private Sub ScrollVinculado_Change()
    '********************* Vinculado ***********************
    FraVinculadoNavega.Left = -ScrollVinculado.Value
    FraVinculadoDados.Left = -ScrollVinculado.Value
End Sub
'***********************************************************
'********************* Vinculado ****************************
'***********************************************************
Private Sub CmdVinculado_GotFocus(Index As Integer)
    ScrollVinculado.Value = 0
    FraVinculadoNavega.Left = 0
End Sub
Private Sub CmdVinculado_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdVinculado_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdVinculado(Index).SetFocus
End Sub
Private Sub CmdVinculado_Click(Index As Integer)
    If TxtGridVinculado(0) = "" Then
        TxtGridVinculado(0).SetFocus
        Exit Sub
    End If
    '********************** GRAVAR ************************
    SQL = "DELETE  LivPisCofinsPautaTmp " + Chr(13)
    SQL = SQL + " WHERE Data = " + MSqlDat(TxtGridVinculado(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO  LivPisCofinsPautaTmp (" + Chr(13)
        SQL = SQL + " Codigo, " + Chr(13)
        SQL = SQL + " Data  , " + Chr(13)
        SQL = SQL + " ValorPis , " + Chr(13)
        SQL = SQL + " ValorCofins ) " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridVinculado(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridVinculado(1)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridVinculado(2)) + ") "
        AbreTabela.SqlSELECT (SQL)
    End If
    '******************************************************
    DisplayVinculado
    '******************************************************
    For A = 0 To 2
        TxtGridVinculado(A) = ""
    Next A
    TxtGridVinculado(0).SetFocus
End Sub
Private Sub DisplayVinculado()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivPisCofinsPautaTmp.Data As " + DBGridVinculado.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPautaTmp.ValorPis As " + DBGridVinculado.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPautaTmp.ValorCofins As " + DBGridVinculado.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  LivPisCofinsPautaTmp"
    SQL = SQL + " ORDER BY LivPisCofinsPautaTmp.Data"
    '******************************************************
    TblGridLivPisCofinsPauta.Close
    TblGridLivPisCofinsPauta.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridVinculado.DataSource = TblGridLivPisCofinsPauta
    If Not (TblGridLivPisCofinsPauta.EOF) Then TblGridLivPisCofinsPauta.MoveLast
End Sub
Private Sub CmdVinculadoFirst_Click()
    If Not (TblGridLivPisCofinsPauta.EOF) Then TblGridLivPisCofinsPauta.MoveFirst
    CmdVinculadoFirst.SetFocus
End Sub
Private Sub CmdVinculadoPrevious_Click()
    If Not TblGridLivPisCofinsPauta.BOF Then TblGridLivPisCofinsPauta.MovePrevious
    If DBGridVinculado.Row < 0 Then TblGridLivPisCofinsPauta.MoveFirst
    CmdVinculadoPrevious.SetFocus
End Sub
Private Sub CmdVinculadoNext_Click()
    If Not TblGridLivPisCofinsPauta.EOF Then TblGridLivPisCofinsPauta.MoveNext
    If DBGridVinculado.Row < 0 Then TblGridLivPisCofinsPauta.MoveLast
    CmdVinculadoNext.SetFocus
End Sub
Private Sub CmdVinculadoLast_Click()
    If Not (TblGridLivPisCofinsPauta.EOF) Then TblGridLivPisCofinsPauta.MoveLast
    CmdVinculadoLast.SetFocus
End Sub
Private Sub DBGridVinculado_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 2
        TxtGridVinculado(A) = DBGridVinculado.Columns(A)
    Next A
End Sub
Private Sub TxtGridVinculado_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    TxtGridVinculado(Index).SelStart = 0
    TxtGridVinculado(Index).SelLength = Len(TxtGridVinculado(Index))
    TxtGridVinculado(Index).BackColor = &H80000016
    ScrollPosicao = 0
    '****************************************************************************************************************************
    If Index = 0 And TxtGridVinculado(0) = "" Then
       TxtGridVinculado(0) = TblWorkEmp("Data")
    End If
    '****************************************************************************************************************************
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridVinculado(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollVinculado.Value = ScrollPosicao
    FraVinculadoNavega.Left = -ScrollVinculado.Value
End Sub
Private Sub TxtGridVinculado_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridVinculado(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridVinculado(Index)
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridVinculado_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridVinculado(0) = "" Then
            For A = 0 To 2
                TxtGridVinculado(A) = ""
            Next A
            CmdVinculado(0).SetFocus
            Exit Sub
        End If
        If Index = 2 Then
            CmdVinculado(0).SetFocus
            Exit Sub
        Else
            If Index = 0 Then TxtGridVinculado(1).SetFocus: Exit Sub
            Sendkeys "{TAB}"
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtGridVinculado_LostFocus(Index As Integer)
    Dim Masc(2) As String
    Masc(0) = "##/##/####"                        'Data
    Masc(1) = "999999#,####"                      'ValorPis
    Masc(2) = "999999#,####"                      'ValorCofins
    TxtGridVinculado(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridVinculado(0) = "" And FocoPoint = False Then
        For A = 0 To 2
            TxtGridVinculado(A) = ""
        Next A
        On Error Resume Next
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
    If Len(TxtGridVinculado(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridVinculado(Index): Mascara: TxtGridVinculado(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivPisCofinsPautaTmp.Data As " + DBGridVinculado.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivPisCofinsPautaTmp.ValorPis As " + DBGridVinculado.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " LivPisCofinsPautaTmp.ValorCofins As " + DBGridVinculado.Columns(2).DataField + "   " + Chr(13)
            SQL = SQL + " FROM   LivPisCofinsPautaTmp" + Chr(13)
            SQL = SQL + " WHERE  LivPisCofinsPautaTmp.Data = " + MSqlDat(TxtGridVinculado(0))
             Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 2
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridVinculado(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridVinculado(A): Mascara: TxtGridVinculado(A) = MascRet
                        End If
                    Else
                        TxtGridVinculado(A) = ""
                    End If
                Next A
                Set TblCons = Nothing
            End If
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    AbreTabela.SqlSELECT (SQL)
End Sub
