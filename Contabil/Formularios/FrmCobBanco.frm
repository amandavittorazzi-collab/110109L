VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmCobBanco 
   Caption         =   "Cadastro de Bancos Febraban"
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
   Icon            =   "FrmCobBanco.frx":0000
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
      Begin VB.Frame FraAgenciaPrincipal 
         Caption         =   "FraAgenciaPrincipal"
         Height          =   3105
         Left            =   450
         TabIndex        =   7
         Top             =   1290
         Width           =   10500
         Begin VB.Frame FraAgencia 
            Caption         =   "FraAgencia"
            Height          =   2800
            Left            =   100
            TabIndex        =   8
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollAgencia 
               Height          =   255
               LargeChange     =   1100
               Left            =   2700
               Max             =   6010
               SmallChange     =   600
               TabIndex        =   13
               Top             =   2340
               Width           =   7400
            End
            Begin VB.Frame FraAgenciaBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   9
               Top             =   2300
               Width           =   1300
               Begin Threed.SSCommand CmdAgencia 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   10
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCobBanco.frx":030A
               End
               Begin Threed.SSCommand CmdAgencia 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   11
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCobBanco.frx":0624
               End
               Begin Threed.SSCommand CmdAgencia 
                  Height          =   300
                  Index           =   2
                  Left            =   600
                  TabIndex        =   12
                  ToolTipText     =   "Classificar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCobBanco.frx":077E
               End
            End
            Begin VB.Frame FraAgenciaBase 
               Caption         =   "FraAgenciaBase"
               Height          =   2100
               Left            =   680
               TabIndex        =   35
               Top             =   120
               Width           =   9500
               Begin VB.Frame FraAgenciaNavega 
                  Caption         =   "FraAgenciaNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   14
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridAgencia 
                     Bindings        =   "FrmCobBanco.frx":0D18
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   15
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
                        DataField       =   "Agencia"
                        Caption         =   "Agência"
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
                        DataField       =   "Cidade"
                        Caption         =   "Cidade"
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
                     BeginProperty Column02 
                        DataField       =   "Uf"
                        Caption         =   "Uf"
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
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   794,835
                        EndProperty
                        BeginProperty Column01 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   4995,213
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   299,906
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraAgenciaDados 
                  Caption         =   "                                                                                           FraAgenciaDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   16
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridAgencia 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     MaxLength       =   2
                     TabIndex        =   19
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridAgencia 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     MaxLength       =   50
                     TabIndex        =   18
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridAgencia 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     MaxLength       =   7
                     TabIndex        =   17
                     ToolTipText     =   "Número da Agência sem o DAC"
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdAgenciaFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCobBanco.frx":0D30
               Style           =   1  'Graphical
               TabIndex        =   20
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdAgenciaPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCobBanco.frx":15FA
               Style           =   1  'Graphical
               TabIndex        =   21
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdAgenciaNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCobBanco.frx":1EC4
               Style           =   1  'Graphical
               TabIndex        =   22
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdAgenciaLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCobBanco.frx":278E
               Style           =   1  'Graphical
               TabIndex        =   24
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin MSComctlLib.Slider CmdAgenciaScroll 
               Height          =   1335
               Left            =   450
               TabIndex        =   25
               Top             =   420
               Width           =   285
               _ExtentX        =   503
               _ExtentY        =   2355
               _Version        =   393216
               OLEDropMode     =   1
               Orientation     =   1
               TickStyle       =   3
            End
         End
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   810
         MaxLength       =   3
         TabIndex        =   2
         Top             =   400
         Width           =   580
      End
      Begin VB.TextBox TxtFantasia 
         Height          =   315
         Left            =   2350
         MaxLength       =   15
         TabIndex        =   4
         Top             =   400
         Width           =   1800
      End
      Begin VB.TextBox TxtNome 
         Height          =   315
         Left            =   4980
         MaxLength       =   50
         TabIndex        =   6
         Top             =   400
         Width           =   6150
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   23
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
         Picture         =   "FrmCobBanco.frx":3058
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
         Picture         =   "FrmCobBanco.frx":37AA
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
         Picture         =   "FrmCobBanco.frx":3EFC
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
         Picture         =   "FrmCobBanco.frx":464E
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
         Picture         =   "FrmCobBanco.frx":4DA0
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
         Left            =   10560
         Top             =   5550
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
         Left            =   90
         Top             =   5400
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
               Picture         =   "FrmCobBanco.frx":533A
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobBanco.frx":5656
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobBanco.frx":5972
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobBanco.frx":5C8E
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobBanco.frx":656A
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobBanco.frx":6886
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobBanco.frx":6CDA
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobBanco.frx":712E
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10560
         TabIndex        =   36
         ToolTipText     =   "EFETIVAR"
         Top             =   4500
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCobBanco.frx":744A
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   120
         TabIndex        =   1
         Top             =   400
         Width           =   585
      End
      Begin VB.Label LblFantasia 
         AutoSize        =   -1  'True
         Caption         =   "&Fantasia :"
         Height          =   210
         Left            =   1560
         TabIndex        =   3
         Top             =   400
         Width           =   705
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   4320
         TabIndex        =   5
         Top             =   400
         Width           =   495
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
Attribute VB_Name = "FrmCobBanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblCobBanco As Recordset
Dim TblCobBancoAux As Recordset
Dim Codigo As String
Dim TabelaCriada As String
'************************************************** AGENCIA **********************************************************************
Dim ColunaAgenciaSel As String
Dim WithEvents TblGridCobBancoAgencia As Recordset
Attribute TblGridCobBancoAgencia.VB_VarHelpID = -1
'************************************************** TABINDEX *********************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '********************************************* AGENCIA **********************************************************************
    TabelaTmp = "CobBancoAgenciaTmp"
    IndiceTmp = "Banco,Agencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela NÃO criada.", vbCritical, TabelaTmp
        End
    End If
    '********************************************* AGENCIA **********************************************************************
    Set TblGridCobBancoAgencia = New Recordset
    '****************************************************************************************************************************
    Ativa_Botao
    PosicionarGrid
    Me.Show
    Ativa_Botao
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Bancos Febraban"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Bancos Febraban"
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
    TxtFantasia.Enabled = True
    TxtNome.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtFantasia.Enabled = False
    TxtNome.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CobBanco WHERE Codigo = " + AspTip + TblCobBanco("Codigo") + AspTip
    Set TblCobBancoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCobBancoAux("Codigo"))) Then TxtCodigo = TblCobBancoAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCobBancoAux("Fantasia"))) Then TxtFantasia = TblCobBancoAux("Fantasia") Else TxtFantasia = ""
    If Not (IsNull(TblCobBancoAux("Nome"))) Then TxtNome = TblCobBancoAux("Nome") Else TxtNome = ""
    Codigo = TxtCodigo
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayAgencia
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
    '********************************************* AGENCIA **********************************************************************
    SQL = " DELETE CobBancoAgenciaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CobBancoAgenciaTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CobBancoAgencia " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Banco = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As TextBox
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": Set CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fantasia": Set CpoTxt(NCpo) = TxtFantasia: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": Set CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A50"
    '********************************************* AGENCIA **********************************************************************
    SQL = " DELETE FROM CobBancoAgencia WHERE Banco = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE CobBanco WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        Mult = False
10
        SQL = " SELECT * FROM CobBanco WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "###": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO CobBanco(" + Chr(13)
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
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        If Mult = True Then
            '************************************* AGENCIA **********************************************************************
            SQL = "UPDATE CobBancoAgenciaTmp SET Banco = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '***************************************** AGENCIA **********************************************************************
        SQL = " INSERT INTO CobBancoAgencia "
        SQL = SQL + " SELECT * FROM CobBancoAgenciaTmp WHERE Banco = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CobBanco SET " + Chr(13)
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
        '***************************************** AGENCIA **********************************************************************
        SQL = " INSERT INTO CobBancoAgencia "
        SQL = SQL + " SELECT * FROM CobBancoAgenciaTmp WHERE Banco = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtFantasia = ""
    TxtNome = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    '********************************************* AGENCIA **********************************************************************
    ScrollAgencia = 0
    For A = 0 To 2
        TxtGridAgencia(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CobBancoAgenciaTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCobBancoAgencia.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCobBancoAgencia.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridAgencia.DataSource = TblGridCobBancoAgencia
    '****************************************************************************************************************************
End Sub
Private Sub PosicionarGrid()
    '********************************************* AGENCIA **********************************************************************
    PosL = 400
    ScrollAgencia.Min = 0
    ScrollAgencia.Value = 0
    ScrollAgencia.Max = 0
    For A = 0 To 2
        TxtGridAgencia(A).Alignment = DBGridAgencia.Columns(A).Alignment
        TxtGridAgencia(A).Top = 0
        TxtGridAgencia(A).Left = PosL
        TxtGridAgencia(A).Width = DBGridAgencia.Columns(A).Width
        ScrollAgencia.Max = ScrollAgencia.Max + DBGridAgencia.Columns(A).Width
        PosL = PosL + DBGridAgencia.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraAgenciaPrincipal.Caption = ""
    FraAgencia.Caption = ""
    FraAgenciaBase.Caption = ""
    FraAgenciaNavega.Caption = ""
    FraAgenciaDados.Caption = ""
    FraAgenciaBase.BorderStyle = 0
    FraAgenciaNavega.BorderStyle = 0
    FraAgenciaDados.BorderStyle = 0
    FraAgenciaBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridAgencia.Left = 100
    DBGridAgencia.Top = 50
    DBGridAgencia.Height = 1500
    DBGridAgencia.Width = PosL
    '****************************************************************************************************************************
    FraAgencia.Left = 100
    FraAgencia.Top = 150
    FraAgencia.Height = 2800
    FraAgencia.Width = 10300
    '****************************************************************************************************************************
    FraAgenciaBase.Left = 700
    FraAgenciaBase.Top = 120
    FraAgenciaBase.Height = 2100
    FraAgenciaBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraAgenciaNavega.Left = 0
    FraAgenciaNavega.Top = 0
    FraAgenciaNavega.Height = 1550
    FraAgenciaNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraAgenciaDados.Left = 0
    FraAgenciaDados.Top = 1500
    FraAgenciaDados.Height = 500
    FraAgenciaDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraAgenciaBotao.Left = 1000
    FraAgenciaBotao.Top = 2300
    FraAgenciaBotao.Height = 400
    FraAgenciaBotao.Width = 1300
    '****************************************************************************************************************************
    CmdAgenciaFirst.Left = 100
    CmdAgenciaFirst.Top = 500
    CmdAgenciaFirst.Height = 300
    CmdAgenciaFirst.Width = 300
    '****************************************************************************************************************************
    CmdAgenciaPrevious.Left = 100
    CmdAgenciaPrevious.Top = 800
    CmdAgenciaPrevious.Height = 300
    CmdAgenciaPrevious.Width = 300
    '****************************************************************************************************************************
    CmdAgenciaNext.Left = 100
    CmdAgenciaNext.Top = 1100
    CmdAgenciaNext.Height = 300
    CmdAgenciaNext.Width = 300
    '****************************************************************************************************************************
    CmdAgenciaLast.Left = 100
    CmdAgenciaLast.Top = 1400
    CmdAgenciaLast.Height = 300
    CmdAgenciaLast.Width = 300
    '****************************************************************************************************************************
    CmdAgenciaScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollAgencia_Change()
    '********************************************* AGENCIA **********************************************************************
    FraAgenciaNavega.Left = -ScrollAgencia.Value
    FraAgenciaDados.Left = -ScrollAgencia.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TabNavegacao.Tab = 1 Then
        CmdAgencia_Click (0)
    End If
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtFantasia = "" Then TxtFantasia.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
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
        SQL = " SELECT Codigo FROM CobBanco ORDER BY Codigo"
        Set TblCobBanco = AbreTabela.SqlSELECT(SQL)
        TblCobBanco.MoveFirst
        Screen.MousePointer = 0
        SQL = " SELECT Count(*) FROM CobBanco"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = MNull(TblCons(0))
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CobBanco.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CobBanco"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCobBanco.Show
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
            SQL = " SELECT Codigo FROM CobBanco WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCobBanco = AbreTabela.SqlSELECT(SQL)
            If Not (TblCobBanco.EOF) Then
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
    TblCobBanco.MoveFirst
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
    If TblCobBanco.BOF Then Exit Sub
    TblCobBanco.MovePrevious
    If TblCobBanco.BOF Then Exit Sub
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
    If TblCobBanco.EOF Then Exit Sub
    TblCobBanco.MoveNext
    If TblCobBanco.EOF Then Exit Sub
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
    TblCobBanco.MoveLast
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
    TblCobBanco.MoveFirst
    TblCobBanco.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CobBanco ORDER BY Codigo"
    Set TblCobBanco = AbreTabela.SqlSELECT(SQL)
    TblCobBanco.MoveFirst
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
    SQL = " SELECT Codigo FROM CobBanco ORDER BY Nome"
    Set TblCobBanco = AbreTabela.SqlSELECT(SQL)
    TblCobBanco.MoveFirst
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
        SQL = " SELECT Max(CobBanco.Codigo) AS Codigo FROM CobBanco"
        Set TblCobBanco = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblCobBanco("Codigo")) Then
            TxtCodigo = "1"
        Else
            TxtCodigo = CStr(Val(TblCobBanco("Codigo")) + 1)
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
        Set Foco = FrmCobBanco.TxtCodigo
        FrmGridCobBanco.Show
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "I" Then
            SendKeys "{TAB}"
        Else
            CmdAgencia(0).SetFocus
        End If
        Exit Sub
    End If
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
    SQL = " SELECT Codigo FROM CobBanco WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCobBanco = AbreTabela.SqlSELECT(SQL)
    If Not (TblCobBanco.EOF) Then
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
            MsgBox "NÃO Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtFantasia_GotFocus()
    TxtFantasia.SelStart = 0
    TxtFantasia.SelLength = Len(TxtFantasia)
    TxtFantasia.BackColor = &H80000016
End Sub
Private Sub TxtFantasia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFantasia_KeyPress(KeyAscii As Integer)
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
Private Sub TxtFantasia_LostFocus()
    TxtFantasia.BackColor = &H80000005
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
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
'*********************************************************************************************************************************
Private Sub CmdAgencia_GotFocus(Index As Integer)
    ScrollAgencia.Value = 0
    FraAgenciaNavega.Left = 0
End Sub
Private Sub CmdAgencia_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdAgencia_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdAgencia(Index).SetFocus
End Sub
Private Sub CmdAgencia_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    If ColunaAgenciaSel = "" Then ColunaAgenciaSel = "Agencia"
    If Index = 2 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " CobBancoAgenciaTmp.Agencia AS " + DBGridAgencia.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CobBancoAgenciaTmp.Cidade AS " + DBGridAgencia.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CobBancoAgenciaTmp.Uf AS " + DBGridAgencia.Columns(2).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " CobBancoAgenciaTmp"
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaAgenciaSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaAgenciaSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",CobBancoAgenciaTmp.Agencia"
        Else
            SQL = SQL + " ORDER BY CobBancoAgenciaTmp.Agencia"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridCobBancoAgencia.Close
        On Error GoTo 0
        TblGridCobBancoAgencia.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridAgencia.DataSource = TblGridCobBancoAgencia
        If Not (TblGridCobBancoAgencia.EOF) Then TblGridCobBancoAgencia.MoveFirst
        '************************************************************************************************************************
        CmdAgenciaDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridAgencia(0) = "" Then
        TxtGridAgencia(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridAgencia(0) = "" Then TxtGridAgencia(0).SetFocus: Exit Sub
    If TxtGridAgencia(1) = "" Then TxtGridAgencia(1) = "CIDADE"
    If TxtGridAgencia(2) = "" Then TxtGridAgencia(2) = "UF"
    '********************************************* GRAVAR ***********************************************************************
    SQL = " DELETE CobBancoAgenciaTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Agencia = " + MSqlStr(TxtGridAgencia(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = " INSERT INTO CobBancoAgenciaTmp (" + Chr(13)
        SQL = SQL + " Banco" + ", " + Chr(13)
        SQL = SQL + " Agencia" + ", " + Chr(13)
        SQL = SQL + " Cidade" + ", " + Chr(13)
        SQL = SQL + " Uf" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridAgencia(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridAgencia(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridAgencia(2)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayAgencia
    '****************************************************************************************************************************
    For A = 0 To 2
        TxtGridAgencia(A) = ""
    Next A
    TxtGridAgencia(0).SetFocus
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    For A = 0 To 2
        TxtGridAgencia(A) = ""
    Next A
    Botao_Gravar
End Sub
Private Sub DisplayAgencia()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CobBancoAgenciaTmp.Agencia AS " + DBGridAgencia.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CobBancoAgenciaTmp.Cidade AS " + DBGridAgencia.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CobBancoAgenciaTmp.Uf AS " + DBGridAgencia.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CobBancoAgenciaTmp"
    SQL = SQL + " ORDER BY CobBancoAgenciaTmp.Agencia"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCobBancoAgencia.Close
    On Error GoTo 0
    TblGridCobBancoAgencia.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridAgencia.DataSource = TblGridCobBancoAgencia
    If Not (TblGridCobBancoAgencia.EOF) Then TblGridCobBancoAgencia.MoveLast
    '****************************************************************************************************************************
    CmdAgenciaScroll.Min = 1
    If TblGridCobBancoAgencia.RecordCount > 2 Then
        CmdAgenciaScroll.Max = TblGridCobBancoAgencia.RecordCount
    Else
        CmdAgenciaScroll.Max = 2
    End If
    CmdAgenciaScroll.Value = CmdAgenciaScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdAgenciaFirst_Click()
    On Error Resume Next
    If Not (TblGridCobBancoAgencia.EOF) Then TblGridCobBancoAgencia.MoveFirst
    CmdAgenciaFirst.SetFocus
    '****************************************************************************************************************************
    CmdAgenciaScroll.Min = 1
    CmdAgenciaScroll.Value = 1
    CmdAgenciaDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdAgenciaPrevious_Click()
    On Error Resume Next
    If Not TblGridCobBancoAgencia.BOF Then TblGridCobBancoAgencia.MovePrevious
    If DBGridAgencia.Row < 0 Then TblGridCobBancoAgencia.MoveFirst
    CmdAgenciaPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdAgenciaScroll.Value > CmdAgenciaScroll.Min Then CmdAgenciaScroll.Value = CmdAgenciaScroll.Value - 1
    CmdAgenciaDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdAgenciaNext_Click()
    On Error Resume Next
    If Not TblGridCobBancoAgencia.EOF Then TblGridCobBancoAgencia.MoveNext
    If DBGridAgencia.Row < 0 Then TblGridCobBancoAgencia.MoveLast
    CmdAgenciaNext.SetFocus
    '****************************************************************************************************************************
    If CmdAgenciaScroll.Value > CmdAgenciaScroll.Min Then CmdAgenciaScroll.Value = CmdAgenciaScroll.Value + 1
    CmdAgenciaDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdAgenciaLast_Click()
    On Error Resume Next
    If Not (TblGridCobBancoAgencia.EOF) Then TblGridCobBancoAgencia.MoveLast
    CmdAgenciaLast.SetFocus
    '****************************************************************************************************************************
    CmdAgenciaScroll.Min = 1
    CmdAgenciaScroll.Value = CmdAgenciaScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdAgenciaScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCobBancoAgencia.EOF) Then TblGridCobBancoAgencia.MoveFirst
    For A = 1 To CmdAgenciaScroll.Value - 1
        If Not TblGridCobBancoAgencia.EOF Then TblGridCobBancoAgencia.MoveNext
    Next A
    If DBGridAgencia.Row < 0 Then TblGridCobBancoAgencia.MoveLast
    CmdAgenciaDisp
End Sub
Private Sub CmdAgenciaDisp()
    On Error Resume Next
    ColunaAgenciaSel = DBGridAgencia.Columns(DBGridAgencia.SelStartCol).DataField
    CmdAgencia(2).ToolTipText = "Classificar por " + ColunaAgenciaSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridAgencia(A) = DBGridAgencia.Columns(A)
    Next A
End Sub
Private Sub DBGridAgencia_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaAgenciaSel = DBGridAgencia.Columns(DBGridAgencia.SelStartCol).DataField
    CmdAgencia(2).ToolTipText = "Classificar por " + ColunaAgenciaSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridAgencia(A) = DBGridAgencia.Columns(A)
    Next A
    TxtGridAgencia(0).SetFocus
End Sub
Private Sub TxtGridAgencia_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    TxtGridAgencia(Index).SelStart = 0
    TxtGridAgencia(Index).SelLength = Len(TxtGridAgencia(Index))
    TxtGridAgencia(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridAgencia(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollAgencia.Value = ScrollPosicao
    FraAgenciaNavega.Left = -ScrollAgencia.Value
End Sub
Private Sub TxtGridAgencia_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridAgencia_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridAgencia(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 2 Then
            CmdAgencia(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridAgencia_LostFocus(Index As Integer)
    Dim Masc(2) As String
    Masc(0) = "#######"                 'Agencia
    Masc(1) = ""                        'Cidade
    Masc(2) = ""                        'Uf
    TxtGridAgencia(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridAgencia(0) = "" And FocoPoint = False Then
        For A = 0 To 2
            TxtGridAgencia(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridAgencia(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridAgencia(Index): Mascara: TxtGridAgencia(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CobBancoAgenciaTmp.Agencia AS " + DBGridAgencia.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CobBancoAgenciaTmp.Cidade AS " + DBGridAgencia.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CobBancoAgenciaTmp.Uf AS " + DBGridAgencia.Columns(2).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CobBancoAgenciaTmp"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CobBancoAgenciaTmp.Agencia = " + MSqlStr(TxtGridAgencia(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 2
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridAgencia(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridAgencia(A): Mascara: TxtGridAgencia(A) = MascRet
                        End If
                    Else
                        TxtGridAgencia(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
