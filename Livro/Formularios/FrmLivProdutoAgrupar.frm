VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmLivProdutoAgrupar 
   Caption         =   "Tabela de Concentrador/Agrupamento de Produtos"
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
   Icon            =   "FrmLivProdutoAgrupar.frx":0000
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
      Begin VB.TextBox TxtDescricao 
         Height          =   315
         Left            =   2220
         MaxLength       =   50
         TabIndex        =   3
         Top             =   270
         Width           =   8955
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10710
         TabIndex        =   33
         ToolTipText     =   "Efetivar"
         Top             =   5100
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivProdutoAgrupar.frx":1472
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4395
         Left            =   180
         TabIndex        =   34
         Top             =   660
         Width           =   11025
         _ExtentX        =   19447
         _ExtentY        =   7752
         _Version        =   393216
         Tabs            =   1
         TabsPerRow      =   1
         TabHeight       =   520
         TabCaption(0)   =   "Produtos de Origem"
         TabPicture(0)   =   "FrmLivProdutoAgrupar.frx":1D4C
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraItemPrincipal"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         Begin VB.Frame FraItemPrincipal 
            Caption         =   "FraItemPrincipal"
            Height          =   3915
            Left            =   250
            TabIndex        =   4
            Top             =   350
            Width           =   10500
            Begin VB.Frame FraItem 
               Caption         =   "FraItem"
               Height          =   2800
               Left            =   100
               TabIndex        =   5
               Top             =   150
               Width           =   10300
               Begin VB.CommandButton CmdItemLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivProdutoAgrupar.frx":1D68
                  Style           =   1  'Graphical
                  TabIndex        =   22
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivProdutoAgrupar.frx":2632
                  Style           =   1  'Graphical
                  TabIndex        =   21
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivProdutoAgrupar.frx":2EFC
                  Style           =   1  'Graphical
                  TabIndex        =   20
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdItemFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivProdutoAgrupar.frx":37C6
                  Style           =   1  'Graphical
                  TabIndex        =   19
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Frame FraItemBase 
                  Caption         =   "FraItemBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   11
                  Top             =   120
                  Width           =   9500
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
                        Index           =   0
                        Left            =   360
                        TabIndex        =   15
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
                        Index           =   2
                        Left            =   930
                        Locked          =   -1  'True
                        TabIndex        =   17
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridItem 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        Locked          =   -1  'True
                        TabIndex        =   18
                        Top             =   0
                        Width           =   280
                     End
                  End
                  Begin VB.Frame FraItemNavega 
                     Caption         =   "FraItemNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   12
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridItem 
                        Bindings        =   "FrmLivProdutoAgrupar.frx":4090
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   13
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
                        ColumnCount     =   4
                        BeginProperty Column00 
                           DataField       =   "Codigo"
                           Caption         =   "Codigo"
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
                           DataField       =   "Ean"
                           Caption         =   "Ean"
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
                        BeginProperty Column03 
                           DataField       =   "Ean13"
                           Caption         =   "Ean13"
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
                              ColumnWidth     =   705,26
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4004,788
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1305,071
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1305,071
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraItemBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   6
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdItem 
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
                     Picture         =   "FrmLivProdutoAgrupar.frx":40A8
                  End
                  Begin Threed.SSCommand CmdItem 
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
                     Picture         =   "FrmLivProdutoAgrupar.frx":43C2
                  End
                  Begin Threed.SSCommand CmdItem 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   9
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmLivProdutoAgrupar.frx":451C
                  End
               End
               Begin VB.HScrollBar ScrollItem 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   10
                  Top             =   2340
                  Width           =   7400
               End
               Begin MSComctlLib.Slider CmdItemScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   23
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
            Begin VB.Label LblNcmDesc 
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1170
               TabIndex        =   36
               Top             =   3240
               Width           =   8835
            End
            Begin VB.Label LblNcm 
               AutoSize        =   -1  'True
               Caption         =   "NCM/DIP:"
               Height          =   210
               Left            =   360
               TabIndex        =   35
               Top             =   3300
               Width           =   645
            End
         End
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   7
         TabIndex        =   2
         Top             =   270
         Width           =   840
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   24
         Top             =   5100
         Width           =   10545
         _Version        =   65536
         _ExtentX        =   18600
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   25
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivProdutoAgrupar.frx":4AB6
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   26
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivProdutoAgrupar.frx":5208
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   27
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
         TabIndex        =   28
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivProdutoAgrupar.frx":595A
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   29
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivProdutoAgrupar.frx":60AC
      End
      Begin VB.OptionButton OptProduto 
         Caption         =   "Produto"
         Height          =   195
         Left            =   5535
         TabIndex        =   30
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   31
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10830
         Top             =   5400
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   90
         Top             =   5340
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
               Picture         =   "FrmLivProdutoAgrupar.frx":67FE
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivProdutoAgrupar.frx":6B1A
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivProdutoAgrupar.frx":6E36
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivProdutoAgrupar.frx":7152
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivProdutoAgrupar.frx":7A2E
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivProdutoAgrupar.frx":7D4A
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivProdutoAgrupar.frx":819E
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivProdutoAgrupar.frx":85F2
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivProdutoAgrupar.frx":890E
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblProduto 
         Caption         =   "&Produto Concentrador :"
         Height          =   540
         Left            =   180
         TabIndex        =   1
         Top             =   150
         Width           =   1080
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   32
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
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmLivProdutoAgrupar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivProdutoAgrupar As Recordset
Dim TblLivProdutoAgruparAux As Recordset
Dim Produto As String
Dim TabelaCriada As String
Dim ColunaItemSel As String
Dim FocoTab As Boolean
'********************************************************************************************************************************
'************************************************* ITEM *************************************************************************
'********************************************************************************************************************************
Dim WithEvents TblGridLivProdutoAgruparItem As Recordset
Attribute TblGridLivProdutoAgruparItem.VB_VarHelpID = -1
'********************************************************************************************************************************
'************************************************* COMPL ************************************************************************
'********************************************************************************************************************************
Dim ColunaComplSel As String
Dim WithEvents TblGridLivProdutoAgruparCompl As Recordset
Attribute TblGridLivProdutoAgruparCompl.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivProdutoAgruparItemTmp"
    IndiceTmp = "Produto,Codigo"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    Set TblGridLivProdutoAgruparItem = New Recordset
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    PosicionarGrid
    Me.Show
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
    '****************************************************************************************************************************
    'HELP
    '****************************************************************************************************************************
    Arq = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
    If Not (ArquivExiste(Arq)) Then
        On Error GoTo ExitBoton
        For A = 1 To 30
            Txt = TlbOpcoes.Buttons(A).Caption
        Next A
ExitBoton:
        On Error GoTo 0
        TlbOpcoes.Buttons(A - 2).Visible = False
        TlbOpcoes.Buttons(A - 1).Visible = False
    End If
    '****************************************************************************************************************************
    Opcao = ""
    MensStatusBar ""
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
    OptProduto.Visible = False
    OptNome.Visible = False
    OptProduto.Value = False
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
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtDescricao.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtDescricao.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivProdutoAgrupar.EOF Or TblLivProdutoAgrupar.BOF Then Exit Sub
    Limpa_Campos
    SQL = " SELECT * FROM LivProdutoAgrupar WHERE Codigo = " + MSqlStr(TblLivProdutoAgrupar("Codigo"))
    Set TblLivProdutoAgruparAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivProdutoAgruparAux("Codigo"))) Then TxtCodigo = Trim(TblLivProdutoAgruparAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblLivProdutoAgruparAux("Descricao"))) Then TxtDescricao = Trim(TblLivProdutoAgruparAux("Descricao")) Else TxtDescricao = ""
    Produto = TxtCodigo
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    DisplayItem
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivProdutoAgruparItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivProdutoAgruparItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivProdutoAgruparItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraItemDados.Enabled = True
    Else
        FraItemDados.Enabled = False
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    TabNavegacao.Tab = 0
    For A = 0 To 3
        TxtGridItem(A) = ""
    Next A
    Botao_Gravar
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Descricao": CpoTxt(NCpo) = TxtDescricao: CpoMas(NCpo) = "A50"
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivProdutoAgruparItem WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** ITEM *************************************************************************
        '************************************************************************************************************************
        SQL = " DELETE LivProdutoAgrupar WHERE Codigo = " + MSqlStr(TxtCodigo)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = " INSERT INTO LivProdutoAgrupar(" + Chr(13)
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
        '************************************************************************************************************************
        '***************************************** ITEM *************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO LivProdutoAgruparItem "
        SQL = SQL + " SELECT * FROM LivProdutoAgruparItemTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivProdutoAgrupar SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '***************************************** ITEM *************************************************************************
        SQL = " INSERT INTO LivProdutoAgruparItem "
        SQL = SQL + " SELECT * FROM LivProdutoAgruparItemTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção !!!"
        Screen.MousePointer = 0
        Exit Sub
    End If
    On Error GoTo 0
ExitSub:
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtDescricao = ""
    LblNcmDesc = ""
    FocoTab = False
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    ScrollItem = 0
    For A = 0 To 3
        TxtGridItem(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE LivProdutoAgruparItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivProdutoAgruparItem.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridLivProdutoAgruparItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivProdutoAgruparItem
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
        '************************************************************************************************************************
        If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
        '************************************************************************************************************************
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
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdConsultar" Then
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptProduto.Visible = True
        OptNome.Visible = True
        Navega.Visible = True
        DoEvents
        OptProduto.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivProdutoAgrupar.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivProdutoAgrupar"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivProdutoAgrupar.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    If Button.Key = "CmdSobre" Then
        HelpHtm = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
        FrmHelpHtm.Show
        Exit Sub
    End If
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    '****************************************************************************************************************************
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
    Limpa_Campos
    'End If
    '****************************************************************************************************************************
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
    TblLivProdutoAgrupar.MoveFirst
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
    If TblLivProdutoAgrupar.BOF Then Exit Sub
    TblLivProdutoAgrupar.MovePrevious
    If TblLivProdutoAgrupar.BOF Then Exit Sub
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
    If TblLivProdutoAgrupar.EOF Then Exit Sub
    TblLivProdutoAgrupar.MoveNext
    If TblLivProdutoAgrupar.EOF Then Exit Sub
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
    TblLivProdutoAgrupar.MoveLast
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
    Navega.SelStart = TblLivProdutoAgrupar.AbsolutePosition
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
    TblLivProdutoAgrupar.MoveFirst
    TblLivProdutoAgrupar.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptProduto_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM LivProdutoAgrupar"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM LivProdutoAgrupar ORDER BY Codigo"
    Set TblLivProdutoAgrupar = AbreTabela.SqlSELECT(SQL)
    TblLivProdutoAgrupar.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNome_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM LivProdutoAgrupar"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadProduto"
    SQL = SQL + " WHERE Codigo IN (SELECT Codigo FROM LivProdutoAgrupar)"
    SQL = SQL + " ORDER BY Nome"
    Set TblLivProdutoAgrupar = AbreTabela.SqlSELECT(SQL)
    TblLivProdutoAgrupar.MoveFirst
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
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtCodigo = ""
            FocoPoint = True
            Set Foco = Me.TxtCodigo
            FrmGridLivProdutoAgrupar.Show
        End If
        If KeyCode = vbKeyF5 Then
            TxtCodigo = ""
            FocoPoint = True
            Set Foco = Me.TxtCodigo
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then
        If TxtGridItem(0).Enabled = True Then
           TabNavegacao.Tab = 0: TxtGridItem(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
    End If
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtGridItem(0).Enabled = True Then
           TabNavegacao.Tab = 0: Sendkeys "{TAB}"
           Exit Sub
        Else
            Sendkeys "{TAB}"
            Exit Sub
        End If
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
    Set TblLivProdutoAgrupar = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivProdutoAgrupar.EOF) Then
        '****************************************************************************************************************************
        SQL = " SELECT P.Dip AS Ncm,D.Nome AS Descricao FROM CadProduto P,CadProdutoTipi D WHERE P.Dip = D.Codigo AND P.Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        LblNcmDesc = TblCons("Ncm") + "-" + TblCons("Descricao")
        Set TblCons = Nothing
        '****************************************************************************************************************************
        If Opcao = "I" Then
            SQL = "SELECT Codigo FROM LivProdutoAgrupar " + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Ler_Tabela
                Me.Hide
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                Set TblCons = Nothing
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Set TblCons = Nothing
            TxtDescricao = TblLivProdutoAgrupar("Nome")
            '******************************************************
            SQL = "SELECT Codigo FROM LivProdutoAgruparItem " + Chr(13)
            SQL = SQL + " WHERE Produto = " + MSqlStr(TxtCodigo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Me.Hide
                MsgBox "Já Cadastrado como Origem do Produto : " + TblCons("Codigo"), vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                Set TblCons = Nothing
                Limpa_Campos
                TxtCodigo = ""
                TxtCodigo.SetFocus
                Exit Sub
            End If
        Else
            SQL = "SELECT Codigo FROM LivProdutoAgrupar " + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Me.Hide
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                Set TblCons = Nothing
                Limpa_Campos
                TxtCodigo = ""
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Set TblCons = Nothing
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
            TxtCodigo = ""
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtDescricao_GotFocus()
    TxtDescricao.SelStart = 0
    TxtDescricao.SelLength = Len(TxtDescricao)
    TxtDescricao.BackColor = &H80000016
End Sub
Private Sub TxtDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdItem(0).SetFocus: Exit Sub
End Sub
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollItem.Min = 0
    ScrollItem.Value = 0
    ScrollItem.Max = 0
    For A = 0 To 3
        TxtGridItem(A).Alignment = DBGridItem.Columns(A).Alignment
        TxtGridItem(A).Top = 0
        TxtGridItem(A).Left = PosL
        TxtGridItem(A).Width = DBGridItem.Columns(A).Width
        ScrollItem.Max = ScrollItem.Max + DBGridItem.Columns(A).Width
        PosL = PosL + DBGridItem.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraItemPrincipal.Caption = ""
    FraItem.Caption = ""
    FraItemBase.Caption = ""
    FraItemNavega.Caption = ""
    FraItemDados.Caption = ""
    FraItemBase.BorderStyle = 0
    FraItemNavega.BorderStyle = 0
    FraItemDados.BorderStyle = 0
    FraItemBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridItem.Left = 100
    DBGridItem.Top = 50
    DBGridItem.Height = 1420
    DBGridItem.Width = PosL
    '****************************************************************************************************************************
    FraItem.Left = 100
    FraItem.Top = 150
    FraItem.Height = 2800
    FraItem.Width = 10300
    '****************************************************************************************************************************
    FraItemBase.Left = 700
    FraItemBase.Top = 120
    FraItemBase.Height = 2100
    FraItemBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraItemNavega.Left = 0
    FraItemNavega.Top = 0
    FraItemNavega.Height = 1500
    FraItemNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraItemDados.Left = 0
    FraItemDados.Top = 1500
    FraItemDados.Height = 500
    FraItemDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraItemBotao.Left = 1000
    FraItemBotao.Top = 2300
    FraItemBotao.Height = 400
    FraItemBotao.Width = 1300
    '****************************************************************************************************************************
    CmdItemFirst.Left = 100
    CmdItemFirst.Top = 500
    CmdItemFirst.Height = 300
    CmdItemFirst.Width = 300
    '****************************************************************************************************************************
    CmdItemPrevious.Left = 100
    CmdItemPrevious.Top = 800
    CmdItemPrevious.Height = 300
    CmdItemPrevious.Width = 300
    '****************************************************************************************************************************
    CmdItemNext.Left = 100
    CmdItemNext.Top = 1100
    CmdItemNext.Height = 300
    CmdItemNext.Width = 300
    '****************************************************************************************************************************
    CmdItemLast.Left = 100
    CmdItemLast.Top = 1400
    CmdItemLast.Height = 300
    CmdItemLast.Width = 300
    '****************************************************************************************************************************
    CmdItemScroll.Left = 500
End Sub
Private Sub ScrollItem_Change()
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    FraItemNavega.Left = -ScrollItem.Value
    FraItemDados.Left = -ScrollItem.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TlbOpcoes.Buttons(1).Enabled = True Then TabNavegacao.Tab = 0: Exit Sub
    If TxtCodigo = "" And TlbOpcoes.Buttons(1).Enabled = False Then TabNavegacao.Tab = 0: FocoTab = True: TxtCodigo.SetFocus: Exit Sub

    '****************************************************************************************************************************
    FraItemDados.Enabled = True
    FraComplDados.Enabled = True
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 0 Then
        If Opcao = "I" Or Opcao = "A" Then
            '****************************************************************************************************************************
            SQL = "DELETE LivProdutoAgruparComplTmp WHERE Item IN (SELECT Item FROM  LivProdutoAgruparComplLstTmp)"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = "INSERT INTO LivProdutoAgruparComplTmp SELECT * FROM LivProdutoAgruparComplLstTmp"
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            CmdItem_Click (0)
        Else
            CmdItem(0).SetFocus
        End If
    End If
    If TabNavegacao.Tab = 1 Then
        If Lista.ListCount = 0 Then
            MsgBox "Não Existem Produtos de Origem", vbExclamation, "Atenção !!!"
            If TxtGridItem(0).Enabled = True Then
               TabNavegacao.Tab = 0: TxtGridItem(0).SetFocus
               Exit Sub
            Else
               CmdOkEfetivar.SetFocus
               Exit Sub
            End If
        End If
        If Lista.ListCount > 0 Then
           Lista.TopIndex = 0
           Lista.ListIndex = 0
           Lista.SetFocus
        End If
    End If
End Sub
'********************************************************************************************************************************
'************************************************* ITEM *************************************************************************
'********************************************************************************************************************************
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
    If ColunaItemSel = "" Then ColunaItemSel = "Codigo"
    If Index = 2 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " LivProdutoAgruparItemTmp.Produto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Ean As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Ean13 As " + DBGridItem.Columns(3).DataField + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivProdutoAgruparItemTmp" + " ," + Chr(13)
        SQL = SQL + " CadProduto"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " LivProdutoAgruparItemTmp.Produto = CadProduto.Codigo " + Chr(13)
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
            SQL = SQL + " ORDER BY " + ColClass + ",LivProdutoAgruparItemTmp.Produto"
        Else
            SQL = SQL + " ORDER BY LivProdutoAgruparItemTmp.Produto"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivProdutoAgruparItem.Close
        On Error GoTo 0
        TblGridLivProdutoAgruparItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridLivProdutoAgruparItem
        If Not (TblGridLivProdutoAgruparItem.EOF) Then TblGridLivProdutoAgruparItem.MoveFirst
        '************************************************************************************************************************
        CmdItemDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        For A = 0 To 3
            TxtGridItem(A) = ""
        Next A
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Index = 0 Then
        If FraItemDados.Enabled = False Then Exit Sub
        If TxtGridItem(0) = "" Then TxtGridItem(0).SetFocus: Exit Sub
        If TxtGridItem(1) = "" Then TxtGridItem(1).SetFocus: Exit Sub
        If TxtGridItem(2) = "" Then TxtGridItem(2) = "0000000000000"
        If TxtGridItem(3) = "" Then TxtGridItem(3) = "0000000000000"
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivProdutoAgruparItemTmp " + Chr(13)
    SQL = SQL + "WHERE Produto = " + MSqlStr(TxtGridItem(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = " INSERT INTO LivProdutoAgruparItemTmp (" + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Produto" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ") "
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayItem
    '****************************************************************************************************************************
    For A = 0 To 3
        TxtGridItem(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub DisplayItem()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " LivProdutoAgruparItemTmp.Produto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Ean As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Ean13 As " + DBGridItem.Columns(3).DataField + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivProdutoAgruparItemTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LivProdutoAgruparItemTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY LivProdutoAgruparItemTmp.Produto"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivProdutoAgruparItem.Close
    On Error GoTo 0
    TblGridLivProdutoAgruparItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivProdutoAgruparItem
    If Not (TblGridLivProdutoAgruparItem.EOF) Then TblGridLivProdutoAgruparItem.MoveLast
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    If TblGridLivProdutoAgruparItem.RecordCount > 2 Then
        CmdItemScroll.Max = TblGridLivProdutoAgruparItem.RecordCount
    Else
        CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridLivProdutoAgruparItem.EOF) Then TblGridLivProdutoAgruparItem.MoveFirst
    CmdItemFirst.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridLivProdutoAgruparItem.BOF Then TblGridLivProdutoAgruparItem.MovePrevious
    If DBGridItem.Row < 0 Then TblGridLivProdutoAgruparItem.MoveFirst
    CmdItemPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridLivProdutoAgruparItem.EOF Then TblGridLivProdutoAgruparItem.MoveNext
    If DBGridItem.Row < 0 Then TblGridLivProdutoAgruparItem.MoveLast
    CmdItemNext.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridLivProdutoAgruparItem.EOF) Then TblGridLivProdutoAgruparItem.MoveLast
    CmdItemLast.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivProdutoAgruparItem.EOF) Then TblGridLivProdutoAgruparItem.MoveFirst
    For A = 1 To CmdItemScroll.Value - 1
        If Not TblGridLivProdutoAgruparItem.EOF Then TblGridLivProdutoAgruparItem.MoveNext
    Next A
    If DBGridItem.Row < 0 Then TblGridLivProdutoAgruparItem.MoveLast
    CmdItemDisp
End Sub
Private Sub CmdItemDisp()
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 3
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 3
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub TxtGridItem_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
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
        If Index = 0 Then
            CmdItem(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = "#####-#"                 'Produto
    Masc(1) = ""                        'Nome
    Masc(2) = "#############"           'Ean
    Masc(3) = "#############"           'Ean13
    TxtGridItem(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridItem(0) = "" And FocoPoint = False Then
        For A = 0 To 3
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
            If TxtGridItem(Index) = TxtCodigo Then
                MsgBox "Não Pode Ser o Mesmo Código do Cabeça", vbExclamation, "Atenção !!!"
                TxtGridItem(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
            SQL = " SELECT Codigo FROM LivProdutoAgrupar " + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtGridItem(Index))
            Set TblConsoK = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsoK.EOF) Then
                MsgBox "Já Consta Como Código do Cabeça de Outra Planilha", vbExclamation, "Atenção !!!"
                TxtGridItem(Index).SetFocus
                Set TblConsoK = Nothing
                Exit Sub
            End If
            Set TblConsoK = Nothing
            SQL = " SELECT Codigo FROM LivProdutoAgruparItem " + Chr(13)
            SQL = SQL + " WHERE Produto = " + MSqlStr(TxtGridItem(Index))
            SQL = SQL + " AND   Codigo <> " + MSqlStr(TxtCodigo)
            Set TblConsoK = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsoK.EOF) Then
                MsgBox "Já Consta Como Código da Planilha " + TblConsoK("Codigo"), vbExclamation, "Atenção !!!"
                TxtGridItem(Index).SetFocus
                Set TblConsoK = Nothing
                Exit Sub
            End If
            Set TblConsoK = Nothing
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " LivProdutoAgruparItemTmp.Produto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Ean As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Ean13 As " + DBGridItem.Columns(3).DataField + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " LivProdutoAgruparItemTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " LivProdutoAgruparItemTmp.Produto = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND  LivProdutoAgruparItemTmp.Produto = " + MSqlStr(TxtGridItem(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 3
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
                SQL = " SELECT Nome,Ean,Ean13,Dip FROM CadProduto " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + MSqlStr(TxtGridItem(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                    TxtGridItem(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridItem(Index + 1) = TblCons("Nome")
                    TxtGridItem(Index + 2) = MNull(TblCons("Ean13"))
                    TxtGridItem(Index + 3) = MNull(TblCons("Ean"))
                    If Left(LblNcmDesc, 8) <> TblCons("Dip") Then
                        MsgBox "O NCM : [" + TblCons("Dip") + "] deste sub-item não é o mesmo", vbExclamation, "Atenção !!!"
                        TxtGridItem(Index + 1) = ""
                        TxtGridItem(Index + 2) = ""
                        TxtGridItem(Index + 3) = ""
                        TxtGridItem(Index).SetFocus
                    End If
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
