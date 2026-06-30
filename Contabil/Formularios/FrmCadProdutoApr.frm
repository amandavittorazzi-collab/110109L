VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmCadProdutoApr 
   Caption         =   "Cadastro de Formação de Aproveitamento e Transformação de Produtos"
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
   Icon            =   "FrmCadProdutoApr.frx":0000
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
      Begin VB.TextBox TxtPercentual 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   10050
         Locked          =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   7
         Top             =   600
         Width           =   945
      End
      Begin VB.Frame FraItemPrincipal 
         Caption         =   "FraItemPrincipal"
         Height          =   3105
         Left            =   390
         TabIndex        =   8
         Top             =   1410
         Width           =   10500
         Begin VB.Frame FraItem 
            Caption         =   "FraItem"
            Height          =   2800
            Left            =   100
            TabIndex        =   9
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollItem 
               Height          =   255
               LargeChange     =   1100
               Left            =   2130
               Max             =   6010
               Min             =   60
               SmallChange     =   600
               TabIndex        =   13
               Top             =   2340
               Value           =   100
               Width           =   7995
            End
            Begin VB.Frame FraItemBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   10
               Top             =   2300
               Width           =   950
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   11
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCadProdutoApr.frx":1472
               End
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   12
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCadProdutoApr.frx":178C
               End
            End
            Begin VB.Frame FraItemBase 
               Caption         =   "FraItemBase"
               Height          =   2100
               Left            =   500
               TabIndex        =   14
               Top             =   120
               Width           =   9600
               Begin VB.Frame FraItemNavega 
                  Caption         =   "FraItemNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   15
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridItem 
                     Bindings        =   "FrmCadProdutoApr.frx":18E6
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   16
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
                        Caption         =   "Código"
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
                     BeginProperty Column02 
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
                     BeginProperty Column03 
                        DataField       =   "Percentual"
                        Caption         =   "Percentual"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,000"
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
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1305,071
                        EndProperty
                        BeginProperty Column02 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   4004,788
                        EndProperty
                        BeginProperty Column03 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1200,189
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraItemDados 
                  Caption         =   "                                                                                           FraItemDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   17
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   3
                     Left            =   1215
                     TabIndex        =   21
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     TabIndex        =   20
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     TabIndex        =   19
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   18
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdItemFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoApr.frx":18FE
               Style           =   1  'Graphical
               TabIndex        =   22
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoApr.frx":21C8
               Style           =   1  'Graphical
               TabIndex        =   23
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoApr.frx":2A92
               Style           =   1  'Graphical
               TabIndex        =   24
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoApr.frx":335C
               Style           =   1  'Graphical
               TabIndex        =   25
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
         End
      End
      Begin VB.TextBox TxtProduto 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   7
         TabIndex        =   2
         Top             =   300
         Width           =   840
      End
      Begin VB.TextBox TxtBarra 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   600
         Width           =   2295
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   26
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
         TabIndex        =   27
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoApr.frx":3C26
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   28
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoApr.frx":4378
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   29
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
         TabIndex        =   30
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoApr.frx":4ACA
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   31
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoApr.frx":521C
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   32
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadProdutoApr.frx":596E
      End
      Begin VB.OptionButton OptProduto 
         Caption         =   "Produto"
         Height          =   195
         Left            =   5535
         TabIndex        =   33
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptBarra 
         Caption         =   "Barra"
         Height          =   195
         Left            =   7360
         TabIndex        =   34
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10890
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
         Left            =   60
         Top             =   5310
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
               Picture         =   "FrmCadProdutoApr.frx":5F08
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoApr.frx":6224
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoApr.frx":6540
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoApr.frx":685C
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoApr.frx":7138
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoApr.frx":7454
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoApr.frx":78A8
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoApr.frx":7CFC
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoApr.frx":8018
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10380
         TabIndex        =   36
         ToolTipText     =   "EFETIVAR"
         Top             =   4560
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCadProdutoApr.frx":8332
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Percentual :"
         Height          =   210
         Left            =   9000
         TabIndex        =   6
         Top             =   600
         Width           =   855
      End
      Begin VB.Label LbProdutoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2040
         TabIndex        =   3
         Top             =   300
         Width           =   8955
      End
      Begin VB.Label LblProduto 
         AutoSize        =   -1  'True
         Caption         =   "&Produto :"
         Height          =   210
         Left            =   150
         TabIndex        =   1
         Top             =   300
         Width           =   645
      End
      Begin VB.Label LbBarra 
         AutoSize        =   -1  'True
         Caption         =   "&Barra :"
         Height          =   210
         Left            =   150
         LinkTimeout     =   20
         TabIndex        =   4
         Top             =   600
         Width           =   495
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   35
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
Attribute VB_Name = "FrmCadProdutoApr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblCadProdutoApr As Recordset
Dim TblCadProdutoAprAux As Recordset
Dim Produto As String
Dim TabelaCriada As String
'*********************************************************************************************************************************
'************************************************** ITEM *************************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoAprItem As Recordset
Attribute TblGridCadProdutoAprItem.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CadProdutoAprItemTmp"
    IndiceTmp = "Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    Set TblGridCadProdutoAprItem = New Recordset
    '****************************************************************************************************************************
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'HELP
    '****************************************************************************************************************************
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
    '****************************************************************************************************************************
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
    OptProduto.Visible = False
    OptBarra.Visible = False
    OptProduto.Value = False
    OptBarra.Value = False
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
    TxtProduto.Enabled = True
    TxtBarra.Enabled = True
    TxtPercentual.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtProduto.Enabled = False
    TxtBarra.Enabled = False
    TxtPercentual.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadProdutoApr WHERE Produto = " + AspTip + TblCadProdutoApr("Produto") + AspTip
    Set TblCadProdutoAprAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadProdutoAprAux("Produto"))) Then TxtProduto = Trim(TblCadProdutoAprAux("Produto")) Else TxtProduto = ""
    If Not (IsNull(TblCadProdutoAprAux("Barra"))) Then TxtBarra = Trim(TblCadProdutoAprAux("Barra")) Else TxtBarra = ""
    If Not (IsNull(TblCadProdutoAprAux("Percentual"))) Then MascTip = "999999#,###": MascCpo = TblCadProdutoAprAux("Percentual"): Mascara: TxtPercentual = MascRet Else TxtPercentual = "0,000"
    Produto = TxtProduto
    BarraProduto
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        On Error GoTo 0
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        TabelaCriada = ""
        CriarTabelaTmp
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        DisplayItem
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtProduto Then Exit Sub
    TabelaCriada = TxtProduto
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoAprItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoAprItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoAprItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Produto = " + AspTip + TxtProduto + AspTip + Chr(13)
    AbreTabela.SqlSELECT (SQL)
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Produto": CpoTxt(NCpo) = TxtProduto: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Barra": CpoTxt(NCpo) = TxtBarra: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "Percentual": CpoTxt(NCpo) = TxtPercentual: CpoMas(NCpo) = "9999#.###"
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE FROM CadProdutoAprItem WHERE Produto=" + AspTip + TxtProduto + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE FROM CadProdutoApr WHERE Produto=" + AspTip + TxtProduto + AspTip
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        SQL = " SELECT Max(Produto) FROM CadProdutoApr"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxProduto = 0
        If Not (TblCons.EOF) Then MaxProduto = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        Mult = False
10
        SQL = " SELECT * FROM CadProdutoApr WHERE Produto = " + AspTip + TxtProduto + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtProduto) < Val(MaxProduto) Then TxtProduto = MaxProduto
            TxtProduto = CStr(Val(TxtProduto) + 1)
            TxtProduto = PFormat(TxtProduto, "#####-#")
            CpoTxt(1) = TxtProduto
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO CadProdutoApr(" + Chr(13)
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
        If Mult = True Then
            '********************************************************************************************************************
            '************************************* ITEM *************************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE CadProdutoAprItemTmp SET Produto = " + AspTip + TxtProduto + AspTip
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '********************************************************************************************************************
            '********************************************************************************************************************
            If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção"
        End If
        '************************************************************************************************************************
        '***************************************** ITEM *************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoAprItem "
        SQL = SQL + " SELECT * FROM CadProdutoAprItemTmp WHERE Produto=" + AspTip + TxtProduto + AspTip
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadProdutoApr SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Produto=" + AspTip + Produto + AspTip
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ITEM *************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoAprItem "
        SQL = SQL + " SELECT * FROM CadProdutoAprItemTmp WHERE Produto=" + AspTip + TxtProduto + AspTip
        AbreTabela.SqlSELECT (SQL)
        'Screen.MousePointer = 0
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção"
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção"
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
    TxtProduto = ""
    LbProdutoDescricao = ""
    TxtBarra = ""
    TxtPercentual = ""
    FocoPoint = False
    TxtProduto.BackColor = &H80000005
'******************* Item **********************************
    ScrollItem = 0
    For A = 0 To 3
        TxtGridItem(A) = ""
    Next A
'***********************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoAprItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridCadProdutoAprItem.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoAprItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridCadProdutoAprItem
'***********************************************************
End Sub
Private Sub Botao_Gravar()
    Dim Controle As Control
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " DBA_TAB_COLUMNS " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "  TABLE_NAME = " + AspTip + UCase("CadProdutoApr") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER =" + MSqlStr(UCase(CaminhoOracle))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " NULLABLE = " + MSqlStr("N") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            For Each Controle In Me
                If TypeOf Controle Is TextBox Then
                    If UCase(Controle.Name) = UCase("Txt" + TblCons("Coluna")) Then
                        If Controle = "" Then TabNavegacao.Tab = Controle.Tag: Controle.SetFocus: Set TblCons = Nothing: Exit Sub
                    End If
                End If
            Next
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    'If TxtProduto  = "" Then TxtProduto.SetFocus : Exit Sub
    'If TxtBarra  = "" Then TxtBarra.SetFocus : Exit Sub
    '****************************************************************************************************************************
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
        TxtProduto.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtProduto.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtProduto.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtProduto.SetFocus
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
        OptProduto.Visible = True
        OptBarra.Visible = True
        Navega.Visible = True
        DoEvents
        OptProduto.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadProdutoApr.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de CadProdutoApr"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadProduto.Show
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
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção")
    If Msg = vbYes Then
        If Produto <> TxtProduto Then
            SQL = " SELECT Produto FROM CadProdutoApr WHERE Produto = " + AspTip + TxtProduto + AspTip
            Set TblCadProdutoApr = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadProdutoApr.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção"
                TxtProduto.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    'OptProduto_Click
    'Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdOkEfetivar_Click()
    Botao_Gravar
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
    TxtProduto.SetFocus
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
    TblCadProdutoApr.MoveFirst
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
    If TblCadProdutoApr.BOF Then Exit Sub
    TblCadProdutoApr.MovePrevious
    If TblCadProdutoApr.BOF Then Exit Sub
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
    If TblCadProdutoApr.EOF Then Exit Sub
    TblCadProdutoApr.MoveNext
    If TblCadProdutoApr.EOF Then Exit Sub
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
    TblCadProdutoApr.MoveLast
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
    Navega.SelStart = TblCadProdutoApr.AbsolutePosition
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
    TblCadProdutoApr.MoveFirst
    TblCadProdutoApr.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptProduto_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM CadProdutoApr"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Produto FROM CadProdutoApr ORDER BY Produto"
    Set TblCadProdutoApr = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoApr.MoveFirst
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
Private Sub OptBarra_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM CadProdutoApr"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Produto FROM CadProdutoApr ORDER BY Barra"
    Set TblCadProdutoApr = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoApr.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptBarra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtProduto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProduto.SelStart = 0
    TxtProduto.SelLength = Len(TxtProduto)
    TxtProduto.BackColor = &H80000016
End Sub
Private Sub TxtProduto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProduto = ""
        FocoPoint = True
        Set Foco = Me.TxtProduto
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProduto_LostFocus()
    TxtProduto.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtProduto = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtProduto = "" Then Exit Sub
    TxtProduto = PFormat(TxtProduto, "#####-#")
    BarraProduto
    SQL = " SELECT Produto FROM CadProdutoApr WHERE Produto = " + AspTip + TxtProduto + AspTip
    Set TblCadProdutoApr = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadProdutoApr.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção"
            Screen.MousePointer = 0
            Limpa_Campos
            TxtProduto.SetFocus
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
            MsgBox "Não Cadastrado com Apr", vbExclamation, "Atenção"
            TxtProduto.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtBarra_GotFocus()
    TxtBarra.SelStart = 0
    TxtBarra.SelLength = Len(TxtBarra)
    TxtBarra.BackColor = &H80000016
End Sub
Private Sub TxtBarra_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBarra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtGridItem(0).SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBarra_LostFocus()
    TxtBarra.BackColor = &H80000005
End Sub
Private Sub TxtPercentual_GotFocus()
    TxtPercentual.SelStart = 0
    TxtPercentual.SelLength = Len(TxtPercentual)
    TxtPercentual.BackColor = &H80000016
End Sub
Private Sub TxtPercentual_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPercentual_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdItem(0).SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPercentual_LostFocus()
    TxtPercentual.BackColor = &H80000005
    If Len(TxtPercentual) <> 0 Then
        MascTip = "999999#,###": MascCpo = TxtPercentual: Mascara: TxtPercentual = MascRet
    End If
End Sub
Private Sub BarraProduto()
    SQL = " SELECT * FROM CadProduto WHERE Codigo = " + AspTip + TxtProduto + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LbProdutoDescricao.Caption = TblCons("Nome") + "   EAN :  " + TblCons("Ean13") + "         " + TblCons("Ean13")
        If TxtBarra = "" Then
            TxtBarra = TblCons("Dum14")
        End If
        Set TblCons = Nothing
    Else
        LbProdutoDescricao.Caption = ""
        If TxtProduto <> "" Then
            MsgBox "Cadastrado", vbExclamation, "Atenção"
            TxtProduto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub PosicionarGrid()
'******************* Item **********************************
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
    DBGridItem.Height = 1420
    DBGridItem.Width = PosL
'***********************************************************
    FraItem.Left = 100
    FraItem.Top = 150
    FraItem.Height = 2800
    FraItem.Width = 10300
'***********************************************************
    FraItemBase.Left = 500
    FraItemBase.Top = 120
    FraItemBase.Height = 2100
    FraItemBase.Width = PosL + 100
'***********************************************************
    FraItemNavega.Left = 0
    FraItemNavega.Top = 0
    FraItemNavega.Height = 1500
    FraItemNavega.Width = PosL + 200
'***********************************************************
    FraItemDados.Left = 0
    FraItemDados.Top = 1500
    FraItemDados.Height = 500
    FraItemDados.Width = PosL + 200
'***********************************************************
    FraItemBotao.Left = 1000
    FraItemBotao.Top = 2300
    FraItemBotao.Height = 400
    FraItemBotao.Width = 950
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
'***********************************************************
'***********************************************************
End Sub
Private Sub ScrollItem_Change()
'******************* Item **********************************
    FraItemNavega.Left = -ScrollItem.Value
    FraItemDados.Left = -ScrollItem.Value
End Sub
'***********************************************************
'******************* Item **********************************
'***********************************************************
Private Sub CmdItem_GotFocus(Index As Integer)
    ScrollItem.Value = 0
    FraItemNavega.Left = 0
End Sub
Private Sub CmdItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    '---------------- GRAVAR -----------------
    SQL = " DELETE CadProdutoAprItemTmp " + Chr(13)
    SQL = SQL + "WHERE Codigo = " + MSqlStr(TxtGridItem(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = " INSERT INTO CadProdutoAprItemTmp (" + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Percentual" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + AspTip + TxtProduto + AspTip + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(3)) + ") " + Chr(13)
         AbreTabela.SqlSELECT (SQL)
    End If
    '---------------------------------------------------------
    DisplayItem
    '---------------------------------------------------------
    For A = 0 To 3
        TxtGridItem(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub DisplayItem()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoAprItemTmp.Codigo As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Ean13 As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoAprItemTmp.Percentual As " + DBGridItem.Columns(3).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoAprItemTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoAprItemTmp.Codigo = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoAprItemTmp.Produto"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridCadProdutoAprItem.Close
    On Error GoTo 0
    TblGridCadProdutoAprItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridCadProdutoAprItem
    If Not (TblGridCadProdutoAprItem.EOF) Then TblGridCadProdutoAprItem.MoveLast
    '---------------------------------------------------------
    SQL = " SELECT SUM(Percentual) AS Total FROM CadProdutoAprItemTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtPercentual = MVal(TblCons("Total"))
    Set TblCons = Nothing
    MascTip = "999999#,###": MascCpo = TxtPercentual: Mascara: TxtPercentual = MascRet
End Sub
Private Sub CmdItemFirst_Click()
    If Not (TblGridCadProdutoAprItem.EOF) Then TblGridCadProdutoAprItem.MoveFirst
    CmdItemFirst.SetFocus
End Sub
Private Sub CmdItemPrevious_Click()
    If Not TblGridCadProdutoAprItem.BOF Then TblGridCadProdutoAprItem.MovePrevious
    If DBGridItem.Row < 0 Then TblGridCadProdutoAprItem.MoveFirst
    CmdItemPrevious.SetFocus
End Sub
Private Sub CmdItemNext_Click()
    If Not TblGridCadProdutoAprItem.EOF Then TblGridCadProdutoAprItem.MoveNext
    If DBGridItem.Row < 0 Then TblGridCadProdutoAprItem.MoveLast
    CmdItemNext.SetFocus
End Sub
Private Sub CmdItemLast_Click()
    If Not (TblGridCadProdutoAprItem.EOF) Then TblGridCadProdutoAprItem.MoveLast
    CmdItemLast.SetFocus
End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 3
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub TxtGridItem_GotFocus(Index As Integer)
    '----------------------------------------------------------------------------------
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridItem(0) = "" Then Botao_Gravar: Exit Sub
        If Index = 0 Then TxtGridItem(3).SetFocus: Exit Sub
        If Index = 3 Then
            If TxtGridItem(3) = "" Then TxtGridItem(3).SetFocus: Exit Sub
            CmdItem(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = "#####-#"                 'Produto
    Masc(1) = "#############"           'Ean13
    Masc(2) = ""                        'Nome
    Masc(3) = "999999#,###"             'Apr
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
            If TxtGridItem(0) = TxtProduto Then
                MsgBox "Mesmo código do Apr", vbExclamation, "Atenção"
            End If
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoAprItemTmp.Codigo As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Ean13 As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoAprItemTmp.Percentual As " + DBGridItem.Columns(3).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoAprItemTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadProdutoAprItemTmp.Codigo = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoAprItemTmp.Produto = " + MSqlStr(TxtGridItem(Index))        'Não Excluir Localização do Item no Tmp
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
                SQL = " SELECT * FROM CadProduto " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + MSqlStr(TxtGridItem(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                     MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                     TxtGridItem(Index).SetFocus
                     Set TblCons = Nothing
                     Exit Sub
                Else
                    TxtGridItem(Index + 1) = TblCons("Ean13")
                    TxtGridItem(Index + 2) = TblCons("Nome")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
