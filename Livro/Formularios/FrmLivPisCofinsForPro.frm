VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivPisCofinsForPro 
   Caption         =   "Cadastro de Alíquotas- Fornecedores x Produtos"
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
   Icon            =   "FrmLivPisCofinsForPro.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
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
      Begin VB.Frame FraItemPrincipal 
         Caption         =   "FraItemPrincipal"
         Height          =   3105
         Left            =   390
         TabIndex        =   7
         Top             =   1020
         Width           =   10500
         Begin VB.Frame FraItem 
            Caption         =   "FraItem"
            Height          =   2800
            Left            =   100
            TabIndex        =   8
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollItem 
               Height          =   255
               LargeChange     =   1100
               Left            =   2700
               Max             =   6010
               SmallChange     =   600
               TabIndex        =   26
               Top             =   2340
               Width           =   7400
            End
            Begin VB.Frame FraItemBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   22
               Top             =   2300
               Width           =   1300
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   23
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivPisCofinsForPro.frx":08CA
               End
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   24
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivPisCofinsForPro.frx":0BE4
               End
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   2
                  Left            =   600
                  TabIndex        =   25
                  ToolTipText     =   "Classificar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivPisCofinsForPro.frx":0D3E
               End
            End
            Begin VB.Frame FraItemBase 
               Caption         =   "FraItemBase"
               Height          =   2100
               Left            =   680
               TabIndex        =   13
               Top             =   120
               Width           =   9500
               Begin VB.Frame FraItemNavega 
                  Caption         =   "FraItemNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   20
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridItem 
                     Bindings        =   "FrmLivPisCofinsForPro.frx":12D8
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   21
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
                     ColumnCount     =   5
                     BeginProperty Column00 
                        DataField       =   "Produto"
                        Caption         =   "Produto"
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
                        DataField       =   "Nome"
                        Caption         =   "Nome"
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
                        DataField       =   "Inicio"
                        Caption         =   "Inicio"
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
                     BeginProperty Column03 
                        DataField       =   "Pis"
                        Caption         =   "Pis"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,00"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column04 
                        DataField       =   "Cofins"
                        Caption         =   "Cofins"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,00"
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
                           ColumnWidth     =   705,26
                        EndProperty
                        BeginProperty Column01 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   4004,788
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column03 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   705,26
                        EndProperty
                        BeginProperty Column04 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   705,26
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraItemDados 
                  Caption         =   "                                                                                           FraItemDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   14
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   4
                     Left            =   1500
                     TabIndex        =   19
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   3
                     Left            =   1215
                     TabIndex        =   18
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     TabIndex        =   17
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     Locked          =   -1  'True
                     TabIndex        =   16
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   15
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdItemFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivPisCofinsForPro.frx":12F0
               Style           =   1  'Graphical
               TabIndex        =   12
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivPisCofinsForPro.frx":1BBA
               Style           =   1  'Graphical
               TabIndex        =   11
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivPisCofinsForPro.frx":2484
               Style           =   1  'Graphical
               TabIndex        =   10
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivPisCofinsForPro.frx":2D4E
               Style           =   1  'Graphical
               TabIndex        =   9
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin MSComctlLib.Slider CmdItemScroll 
               Height          =   1335
               Left            =   450
               TabIndex        =   27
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
      Begin VB.TextBox TxtFornecedor 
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
         TabIndex        =   5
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
         Left            =   120
         Top             =   4500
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
               Picture         =   "FrmLivPisCofinsForPro.frx":3618
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsForPro.frx":3934
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsForPro.frx":3C50
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsForPro.frx":3F6C
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsForPro.frx":4848
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsForPro.frx":4B64
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsForPro.frx":4FB8
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsForPro.frx":540C
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofinsForPro.frx":5728
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10000
         TabIndex        =   4
         ToolTipText     =   "EFETIVAR"
         Top             =   4500
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   952
         _StockProps     =   78
         Picture         =   "FrmLivPisCofinsForPro.frx":5A42
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Fornecedor :"
         Height          =   210
         Left            =   540
         TabIndex        =   1
         Top             =   300
         Width           =   1065
      End
      Begin VB.Label LblFornecedorNome 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2730
         TabIndex        =   3
         Top             =   300
         Width           =   8295
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   6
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
Attribute VB_Name = "FrmLivPisCofinsForPro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TabelaCriada As String
'********************* Item ****************************
Dim WithEvents TblGridLivPisCofinsForPro As Recordset
Attribute TblGridLivPisCofinsForPro.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '******************* Item **********************************
    TabelaTmp = "LivPisCofinsForProTmp"
    IndiceTmp = "Empresa,Fornecedor,Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '******************* Item **********************************
        Set TblGridLivPisCofinsForPro = New Recordset
    '***********************************************************
    PosicionarGrid
    Me.Show
    Ativa_Botao
    Desativa_Campos
    Limpa_Campos
    TxtFornecedor.BackColor = &H80000016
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
    TxtFornecedor.Enabled = True
    FraItemPrincipal.Enabled = True
    CmdOkEfetivar.Visible = True
End Sub
Private Sub Desativa_Campos()
    TxtFornecedor.Enabled = False
    FraItemPrincipal.Enabled = False
    CmdOkEfetivar.Visible = False
End Sub
Private Sub Ler_Tabela()
'***********************************************************
'***********************************************************
'***********************************************************
    On Error GoTo 0
'***********************************************************
    TabelaCriada = ""
    CriarTabelaTmp
'***********************************************************
    DisplayItem
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtFornecedor Then Exit Sub
    TabelaCriada = TxtFornecedor
'******************* Item **********************************
    SQL = "DELETE LivPisCofinsForProTmp"
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = "INSERT INTO LivPisCofinsForProTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivPisCofinsForPro " + Chr(13)
    SQL = SQL + " WHERE Fornecedor =" + MSqlStr(TxtFornecedor) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    If Opcao = "I" Or Opcao = "A" Then
       FraItemDados.Enabled = True
    Else
       FraItemDados.Enabled = False
    End If
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    '********************* Item ***************************
    SQL = "DELETE LivPisCofinsForPro" + Chr(13)
    SQL = SQL + " WHERE Fornecedor =" + MSqlStr(TxtFornecedor) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    SQL = "INSERT INTO LivPisCofinsForPro "
    SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_LivPisCofinsForProTmp" + Chr(13)
    SQL = SQL + " WHERE Fornecedor =" + MSqlStr(TxtFornecedor)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '******************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Limpa_Campos()
'******************* Item **********************************
    ScrollItem = 0
    For A = 0 To 4
        TxtGridItem(A) = ""
    Next A
'***********************************************************
    On Error Resume Next
    SQL = "DELETE LivPisCofinsForProTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridLivPisCofinsForPro.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivPisCofinsForPro.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivPisCofinsForPro
'***********************************************************
    TxtFornecedor = ""
    LblFornecedorNome.Caption = ""
    FocoPoint = False
    TxtFornecedor.BackColor = &H80000005
End Sub

Private Sub PosicionarGrid()
'******************* Item **********************************
    PosL = 400
    ScrollItem.Min = 0
    ScrollItem.Value = 0
    ScrollItem.Max = 0
    For A = 0 To 4
        TxtGridItem(A).Alignment = DBGridItem.Columns(A).Alignment
        TxtGridItem(A).Top = 0
        TxtGridItem(A).Left = PosL
        TxtGridItem(A).Width = DBGridItem.Columns(A).Width
        ScrollItem.Max = ScrollItem.Max + DBGridItem.Columns(A).Width
        PosL = PosL + DBGridItem.Columns(A).Width
    Next A
'***********************************************************
    FraItemPrincipal.Caption = ""
    FraItem.Caption = ""
    FraItemBase.Caption = ""
    FraItemNavega.Caption = ""
    FraItemDados.Caption = ""
    FraItemBase.BorderStyle = 0
    FraItemNavega.BorderStyle = 0
    FraItemDados.BorderStyle = 0
    FraItemBotao.BorderStyle = 0
'***********************************************************
    DBGridItem.Left = 100
    DBGridItem.Top = 50
    DBGridItem.Height = 1500
    DBGridItem.Width = PosL
'***********************************************************
    FraItem.Left = 100
    FraItem.Top = 150
    FraItem.Height = 2800
    FraItem.Width = 10300
'***********************************************************
    FraItemBase.Left = 700
    FraItemBase.Top = 120
    FraItemBase.Height = 2100
    FraItemBase.Width = PosL + 100
'***********************************************************
    FraItemNavega.Left = 0
    FraItemNavega.Top = 0
    FraItemNavega.Height = 1550
    FraItemNavega.Width = PosL + 200
'***********************************************************
    FraItemDados.Left = 0
    FraItemDados.Top = 1600
    FraItemDados.Height = 500
    FraItemDados.Width = PosL + 200
'***********************************************************
    FraItemBotao.Left = 1000
    FraItemBotao.Top = 2300
    FraItemBotao.Height = 400
    FraItemBotao.Width = 1300
'***********************************************************
    CmdItemFirst.Left = 100
    CmdItemFirst.Top = 500
    CmdItemFirst.Height = 300
    CmdItemFirst.Width = 300
'***********************************************************
    CmdItemPrevious.Left = 100
    CmdItemPrevious.Top = 800
    CmdItemPrevious.Height = 300
    CmdItemPrevious.Width = 300
'***********************************************************
    CmdItemNext.Left = 100
    CmdItemNext.Top = 1100
    CmdItemNext.Height = 300
    CmdItemNext.Width = 300
'***********************************************************
    CmdItemLast.Left = 100
    CmdItemLast.Top = 1400
    CmdItemLast.Height = 300
    CmdItemLast.Width = 300
'***********************************************************
    CmdItemScroll.Left = 500
'***********************************************************
End Sub
Private Sub ScrollItem_Change()
'******************* Item **********************************
    FraItemNavega.Left = -ScrollItem.Value
    FraItemDados.Left = -ScrollItem.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
'***********************************************************
    If Opcao = "I" Or Opcao = "A" Then
       FraItemDados.Enabled = True
    Else
       FraItemDados.Enabled = False
    End If
'***********************************************************
    If TabNavegacao.Tab = 1 Then
        If Opcao = "I" Or Opcao = "A" Then
           CmdItem_Click (0)
        Else
           CmdItem(0).SetFocus
        End If
    End If
End Sub
Private Sub Botao_Gravar()
    If TxtFornecedor = "" Then TxtFornecedor.SetFocus: Exit Sub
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
        TxtFornecedor.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtFornecedor.SetFocus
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
        Imprimir.ReportFileName = CaminhoRelatorio + "LivPisCofinsForPro.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Tabalela de Comissões por Produto"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivPisCofinsForPro.Show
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
    TxtFornecedor.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtFornecedor_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFornecedor.SelStart = 0
    TxtFornecedor.SelLength = Len(TxtFornecedor)
    TxtFornecedor.BackColor = &H80000016
End Sub
Private Sub TxtFornecedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFornecedor = ""
        FocoPoint = True
        Set Foco = Me.TxtFornecedor
        FrmGridCadFornecedor.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFornecedor_KeyPress(KeyAscii As Integer)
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
        CmdItem(0).SetFocus
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFornecedor_LostFocus()
    '******************************************************
    TxtFornecedor.BackColor = &H80000005
    MensStatusBar ""
    '******************************************************
    If TxtFornecedor = "" Then Exit Sub
    TxtFornecedor = PFormat(TxtFornecedor, "#####-#")
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TxtFornecedor)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblFornecedorNome.Caption = TblCons("Nome") + "       CNPJ/CPF:" + TblCons("CnpjCpf")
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
            TxtFornecedor = ""
            TxtFornecedor.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtFornecedor = "" Then Exit Sub
    For A = 0 To 4
        TxtGridItem(A) = ""
    Next A
    Botao_Gravar
End Sub
'***********************************************************
'******************* Item **********************************
'***********************************************************
Private Sub CmdItem_GotFocus(Index As Integer)
    ScrollItem.Value = 0
    FraItemNavega.Left = 0
End Sub
Private Sub CmdItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdItem(Index).SetFocus
End Sub
Private Sub CmdItem_Click(Index As Integer)
    If TxtFornecedor = "" Then Exit Sub
    If ColunaItemSel = "" Then ColunaItemSel = "Produto"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivPisCofinsForProTmp.Produto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " LivPisCofinsForProTmp.Inicio As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " LivPisCofinsForProTmp.Pis As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " LivPisCofinsForProTmp.Cofins As " + DBGridItem.Columns(4).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivPisCofinsForProTmp" + " ," + Chr(13)
        SQL = SQL + " CadProduto"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " LivPisCofinsForProTmp.Produto = CadProduto.Codigo " + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaItemSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaItemSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",LivPisCofinsForProTmp.Produto"
        Else
            SQL = SQL + " ORDER BY LivPisCofinsForProTmp.Produto"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridLivPisCofinsForPro.Close
        On Error GoTo 0
        TblGridLivPisCofinsForPro.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridLivPisCofinsForPro
        If Not (TblGridLivPisCofinsForPro.EOF) Then TblGridLivPisCofinsForPro.MoveFirst
        '---------------------------------------------------------
        CmdItemDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '-----------------------------------------
    If TxtGridItem(0) = "" Then TxtGridItem(0).SetFocus: Exit Sub
    If TxtGridItem(1) = "" Then TxtGridItem(1).SetFocus: Exit Sub
    If TxtGridItem(2) = "" Then TxtGridItem(2).SetFocus: Exit Sub
    If TxtGridItem(3) = "" Then TxtGridItem(3).SetFocus: Exit Sub
    If TxtGridItem(4) = "" Then TxtGridItem(4).SetFocus: Exit Sub
    '---------------- GRAVAR -----------------
    SQL = "DELETE LivPisCofinsForProTmp " + Chr(13)
    SQL = SQL + "WHERE Produto = " + MSqlStr(TxtGridItem(0))
    SQL = SQL + "AND   Inicio = " + MSqlDat(TxtGridItem(2))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivPisCofinsForProTmp (" + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Fornecedor" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Inicio" + ", " + Chr(13)
        SQL = SQL + "Pis" + ", " + Chr(13)
        SQL = SQL + "Cofins" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtFornecedor) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
        SQL = SQL + MSqlDat(TxtGridItem(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(4)) + ") " + Chr(13)
         AbreTabela.SqlSELECT (SQL)
    End If
    '---------------------------------------------------------
    DisplayItem
    '---------------------------------------------------------
    For A = 0 To 4
        TxtGridItem(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub DisplayItem()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivPisCofinsForProTmp.Produto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsForProTmp.Inicio As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsForProTmp.Pis As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsForProTmp.Cofins As " + DBGridItem.Columns(4).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivPisCofinsForProTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LivPisCofinsForProTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY LivPisCofinsForProTmp.Produto"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridLivPisCofinsForPro.Close
    On Error GoTo 0
    TblGridLivPisCofinsForPro.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivPisCofinsForPro
    If Not (TblGridLivPisCofinsForPro.EOF) Then TblGridLivPisCofinsForPro.MoveLast
'***********************************************************
    CmdItemScroll.Min = 1
    If TblGridLivPisCofinsForPro.RecordCount > 2 Then
       CmdItemScroll.Max = TblGridLivPisCofinsForPro.RecordCount
    Else
       CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
'***********************************************************
End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridLivPisCofinsForPro.EOF) Then TblGridLivPisCofinsForPro.MoveFirst
    CmdItemFirst.SetFocus
'***********************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridLivPisCofinsForPro.BOF Then TblGridLivPisCofinsForPro.MovePrevious
    If DBGridItem.Row < 0 Then TblGridLivPisCofinsForPro.MoveFirst
    CmdItemPrevious.SetFocus
'***********************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridLivPisCofinsForPro.EOF Then TblGridLivPisCofinsForPro.MoveNext
    If DBGridItem.Row < 0 Then TblGridLivPisCofinsForPro.MoveLast
    CmdItemNext.SetFocus
'***********************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
'***********************************************************
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridLivPisCofinsForPro.EOF) Then TblGridLivPisCofinsForPro.MoveLast
    CmdItemLast.SetFocus
'***********************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
'***********************************************************
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivPisCofinsForPro.EOF) Then TblGridLivPisCofinsForPro.MoveFirst
    For A = 1 To CmdItemScroll.Value - 1
        If Not TblGridLivPisCofinsForPro.EOF Then TblGridLivPisCofinsForPro.MoveNext
    Next A
    If DBGridItem.Row < 0 Then TblGridLivPisCofinsForPro.MoveLast
    CmdItemDisp
End Sub
Private Sub CmdItemDisp()
   On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 4
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 4
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub TxtGridItem_GotFocus(Index As Integer)
    '----------------------------------------------------------------------------------
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    If Index = 2 Then
        If (TxtGridItem(Index) = "" Or Val(TxtGridItem(Index)) = 0) Then
            TxtGridItem(Index) = CStr(TblWorkEmp("Data"))
        End If
    End If
    '---------------------------------------------------------
    TxtGridItem(Index).SelStart = 0
    TxtGridItem(Index).SelLength = Len(TxtGridItem(Index))
    TxtGridItem(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridItem(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollItem.Value = ScrollPosicao
    FraItemNavega.Left = -ScrollItem.Value
End Sub
Private Sub TxtGridItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridItem(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridItem(Index)
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridItem(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridItem(2).SetFocus: Exit Sub
        If Index = 4 Then
            CmdItem(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    'FAÇATRATAMENTO DE CAMPO NUMERICO
   'If Index = 0 Then
   '    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
   '    If KeyAscii = Asc("-") Then Exit Sub
   '    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
   'End If
   'If Index = 1 Then
   '    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
   '    If KeyAscii = Asc(",") Then Exit Sub
   '    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
   'End If
   'If Index = 2 Then
   '    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
   'End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(4) As String
    Masc(0) = "#####-#"                 'Produto
    Masc(1) = ""                        'Nome
    Masc(2) = "##/##/####"              'Inicio
    Masc(3) = "99#.##"                  'Pis
    Masc(4) = "99#.##"                  'Cofins
    TxtGridItem(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridItem(0) = "" And FocoPoint = False Then
        For A = 0 To 4
            TxtGridItem(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridItem(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridItem(Index): Mascara: TxtGridItem(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivPisCofinsForProTmp.Produto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " LivPisCofinsForProTmp.Inicio As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " LivPisCofinsForProTmp.Pis As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " LivPisCofinsForProTmp.Cofins As " + DBGridItem.Columns(4).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " LivPisCofinsForProTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " LivPisCofinsForProTmp.Produto = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND  LivPisCofinsForProTmp.Produto = " + MSqlStr(TxtGridItem(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 4
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridItem(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridItem(A): Mascara: TxtGridItem(A) = MascRet
                        End If
                    Else
                        TxtGridItem(A) = ""
                    End If
                Next A
            Else
                Set TblCons = Nothing
                SQL = "SELECT * FROM CadProduto " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + MSqlStr(TxtGridItem(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                     MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
                     TxtGridItem(Index).SetFocus
                     Set TblCons = Nothing
                     Exit Sub
                Else
                    TxtGridItem(Index + 1) = TblCons("Nome")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
