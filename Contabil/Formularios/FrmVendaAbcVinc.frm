VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmVendaAbcVinc 
   Caption         =   "Cadastro de Vínculações de Produtos na Curva Abc"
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
   Icon            =   "FrmVendaAbcVinc.frx":0000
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
      Begin VB.TextBox TxtValidade 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9000
         MaxLength       =   10
         TabIndex        =   12
         Top             =   1170
         Width           =   1560
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9000
         MaxLength       =   10
         TabIndex        =   10
         Top             =   840
         Width           =   1560
      End
      Begin VB.Frame FraItemPrincipal 
         Caption         =   "FraItemPrincipal"
         Height          =   3105
         Left            =   270
         TabIndex        =   13
         Top             =   1530
         Width           =   10500
         Begin VB.Frame FraItem 
            Caption         =   "FraItem"
            Height          =   2800
            Left            =   100
            TabIndex        =   14
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollItem 
               Height          =   255
               LargeChange     =   1100
               Left            =   2130
               Max             =   6010
               Min             =   60
               SmallChange     =   600
               TabIndex        =   19
               Top             =   2340
               Value           =   100
               Width           =   7995
            End
            Begin VB.Frame FraItemBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   15
               Top             =   2300
               Width           =   950
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   16
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmVendaAbcVinc.frx":030A
               End
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   17
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmVendaAbcVinc.frx":0624
               End
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   2
                  Left            =   600
                  TabIndex        =   18
                  ToolTipText     =   "Sub-Item"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmVendaAbcVinc.frx":077E
               End
            End
            Begin VB.Frame FraItemBase 
               Caption         =   "FraItemBase"
               Height          =   2100
               Left            =   500
               TabIndex        =   20
               Top             =   120
               Width           =   9600
               Begin VB.Frame FraItemNavega 
                  Caption         =   "FraItemNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   21
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridItem 
                     Bindings        =   "FrmVendaAbcVinc.frx":15D0
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   22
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
                        DataField       =   "Nomecomplementar"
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
                        DataField       =   "Quantidade"
                        Caption         =   "Qtd.Simulador"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column03 
                        DataField       =   "Praticado"
                        Caption         =   "Praticado"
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
                        DataField       =   "Custo"
                        Caption         =   "Custo"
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
                           ColumnWidth     =   705,26
                        EndProperty
                        BeginProperty Column01 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   5504,882
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1094,74
                        EndProperty
                        BeginProperty Column03 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   854,929
                        EndProperty
                        BeginProperty Column04 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   854,929
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraItemDados 
                  Caption         =   "                                                                                           FraItemDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   23
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   4
                     Left            =   1560
                     TabIndex        =   28
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   3
                     Left            =   1260
                     TabIndex        =   27
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   960
                     TabIndex        =   26
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     Locked          =   -1  'True
                     TabIndex        =   25
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   24
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdItemFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmVendaAbcVinc.frx":15E8
               Style           =   1  'Graphical
               TabIndex        =   29
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmVendaAbcVinc.frx":1EB2
               Style           =   1  'Graphical
               TabIndex        =   30
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmVendaAbcVinc.frx":277C
               Style           =   1  'Graphical
               TabIndex        =   31
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmVendaAbcVinc.frx":3046
               Style           =   1  'Graphical
               TabIndex        =   32
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
         End
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1560
         MaxLength       =   10
         TabIndex        =   2
         Top             =   210
         Width           =   1200
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   6
         Top             =   510
         Width           =   9000
      End
      Begin VB.TextBox TxtUsuario 
         Height          =   285
         Left            =   6960
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   4
         Top             =   210
         Width           =   3600
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   645
         Left            =   1560
         MaxLength       =   255
         TabIndex        =   8
         Top             =   810
         Width           =   5430
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   33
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
         TabIndex        =   34
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaAbcVinc.frx":3910
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   35
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaAbcVinc.frx":4062
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   36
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
         TabIndex        =   37
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaAbcVinc.frx":47B4
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   38
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaAbcVinc.frx":4F06
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   39
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmVendaAbcVinc.frx":5658
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   5535
         TabIndex        =   40
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptDescricao 
         Caption         =   "Descricao"
         Height          =   195
         Left            =   7360
         TabIndex        =   41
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
            NumListImages   =   9
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaAbcVinc.frx":5BF2
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaAbcVinc.frx":5F0E
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaAbcVinc.frx":622A
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaAbcVinc.frx":6546
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaAbcVinc.frx":6E22
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaAbcVinc.frx":713E
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaAbcVinc.frx":7592
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaAbcVinc.frx":79E6
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaAbcVinc.frx":7D02
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Validade :"
         Height          =   210
         Left            =   8310
         TabIndex        =   11
         Top             =   1230
         Width           =   720
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   8310
         TabIndex        =   9
         Top             =   900
         Width           =   420
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   390
         TabIndex        =   1
         Top             =   210
         Width           =   690
      End
      Begin VB.Label LblDescrição 
         AutoSize        =   -1  'True
         Caption         =   "&Descrição :"
         Height          =   210
         Left            =   390
         TabIndex        =   5
         Top             =   510
         Width           =   825
      End
      Begin VB.Label LblUsuário 
         AutoSize        =   -1  'True
         Caption         =   "&Usuário :"
         Height          =   210
         Left            =   6210
         TabIndex        =   3
         Top             =   240
         Width           =   645
      End
      Begin VB.Label LblObservação 
         AutoSize        =   -1  'True
         Caption         =   "&Observação :"
         Height          =   210
         Left            =   390
         TabIndex        =   7
         Top             =   810
         Width           =   990
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   42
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
Attribute VB_Name = "FrmVendaAbcVinc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblVendaAbcVinc As Recordset
Dim TblVendaAbcVincAux As Recordset
Dim Registro As String
Dim TabelaCriada As String
'*********************************************************************************************************************************
'************************************************** ITEM *************************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridVendaAbcVincItem As Recordset
Attribute TblGridVendaAbcVincItem.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
     '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "VendaAbcVincItemTmp"
    IndiceTmp = "Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    Set TblGridVendaAbcVincItem = New Recordset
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
    OptRegistro.Visible = False
    OptDescricao.Visible = False
    OptRegistro.Value = False
    OptDescricao.Value = False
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
    TxtRegistro.Enabled = True
    TxtDescricao.Enabled = True
    TxtUsuario.Enabled = True
    TxtObservacao.Enabled = True
    TxtData.Enabled = True
    TxtValidade.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtDescricao.Enabled = False
    TxtUsuario.Enabled = False
    TxtObservacao.Enabled = False
    TxtData.Enabled = False
    TxtValidade.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM VendaAbcVinc WHERE Registro = " + AspTip + TblVendaAbcVinc("Registro") + AspTip
    Set TblVendaAbcVincAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblVendaAbcVincAux("Registro"))) Then TxtRegistro = Trim(TblVendaAbcVincAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblVendaAbcVincAux("Descricao"))) Then TxtDescricao = Trim(TblVendaAbcVincAux("Descricao")) Else TxtDescricao = ""
    If Not (IsNull(TblVendaAbcVincAux("Usuario"))) Then TxtUsuario = Trim(TblVendaAbcVincAux("Usuario")) Else TxtUsuario = ""
    If Not (IsNull(TblVendaAbcVincAux("Observacao"))) Then TxtObservacao = Trim(TblVendaAbcVincAux("Observacao")) Else TxtObservacao = ""
    If Not (IsNull(TblVendaAbcVincAux("Data"))) Then TxtData = Trim(TblVendaAbcVincAux("Data")) Else TxtData = ""
    If Not (IsNull(TblVendaAbcVincAux("Validade"))) Then TxtValidade = Trim(TblVendaAbcVincAux("Validade")) Else TxtValidade = ""
    Registro = TxtRegistro
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayItem
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro Then Exit Sub
    TabelaCriada = TxtRegistro
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaAbcVincItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaAbcVincItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaAbcVincItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Descricao": CpoTxt(NCpo) = TxtDescricao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = TxtUsuario: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Validade": CpoTxt(NCpo) = TxtValidade: CpoMas(NCpo) = "##/##/####"
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE FROM VendaAbcVincItem WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM VendaAbcVinc WHERE Registro=" + MSqlStr(TxtRegistro)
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
        SQL = "SELECT Max(Registro) FROM VendaAbcVinc"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxRegistro = 0
        If Not (TblCons.EOF) Then MaxRegistro = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM VendaAbcVinc WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtRegistro) < Val(MaxRegistro) Then TxtRegistro = MaxRegistro
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
            CpoTxt(1) = TxtRegistro
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO VendaAbcVinc(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES (" + Chr(13)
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
        AbreTabela.SqlSELECT (SQL)
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção ! ! !"
        If Mult = True Then
            '********************************************************************************************************************
            '************************************* ITEM *************************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE VendaAbcVincItemTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        '***************************************** ITEM *************************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaAbcVincItem "
        SQL = SQL + " SELECT * FROM VendaAbcVincItemTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE VendaAbcVinc SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Registro=" + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ITEM *************************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaAbcVincItem "
        SQL = SQL + " SELECT * FROM VendaAbcVincItemTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção ! ! !"
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox UCase(Ms), vbCritical, "Atenção!"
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
    TxtRegistro = ""
    TxtDescricao = ""
    TxtUsuario = ""
    TxtObservacao = ""
    TxtData = ""
    TxtValidade = ""
    '****************************************************************************************************************************
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    ScrollItem = 0
    For A = 0 To 4
        TxtGridItem(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE VendaAbcVincItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaAbcVincItem.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridVendaAbcVincItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridVendaAbcVincItem
    '****************************************************************************************************************************
End Sub
Private Sub Botao_Gravar()
    Dim Controle As Control
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ALL_TAB_COLUMNS " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "  TABLE_NAME = " + AspTip + UCase("VendaAbcVinc") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER =" + AspTip + UCase(CaminhoOracle) + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " NULLABLE = " + AspTip + "N" + AspTip + Chr(13)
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
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    'If TxtRegistro  = "" Then TxtRegistro.SetFocus : Exit Sub
    'If TxtDescricao  = "" Then TxtDescricao.SetFocus : Exit Sub
    'If TxtUsuario  = "" Then TxtUsuario.SetFocus : Exit Sub
    'If TxtObservacao  = "" Then TxtObservacao.SetFocus : Exit Sub
    'If TxtData  = "" Then TxtData.SetFocus : Exit Sub
    'If TxtValidade  = "" Then TxtValidade.SetFocus : Exit Sub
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
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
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
        OptRegistro.Visible = True
        OptDescricao.Visible = True
        Navega.Visible = True
        DoEvents
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";PWD=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "VendaAbcVinc.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de VendaAbcVinc"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridVendaAbcVinc.Show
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
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM VendaAbcVinc WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblVendaAbcVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblVendaAbcVinc.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção ! ! !"
                TxtRegistro.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    'OptRegistro_Click
    'Proximo.SetFocus
    Exit Sub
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
    TxtRegistro.SetFocus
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
    TblVendaAbcVinc.MoveFirst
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
    If TblVendaAbcVinc.BOF Then Exit Sub
    TblVendaAbcVinc.MovePrevious
    If TblVendaAbcVinc.BOF Then Exit Sub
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
    If TblVendaAbcVinc.EOF Then Exit Sub
    TblVendaAbcVinc.MoveNext
    If TblVendaAbcVinc.EOF Then Exit Sub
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
    TblVendaAbcVinc.MoveLast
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
    Navega.SelStart = TblVendaAbcVinc.AbsolutePosition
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
    TblVendaAbcVinc.MoveFirst
    TblVendaAbcVinc.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM VendaAbcVinc"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaAbcVinc ORDER BY Registro"
    Set TblVendaAbcVinc = AbreTabela.SqlSELECT(SQL)
    TblVendaAbcVinc.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptDescricao_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM VendaAbcVinc"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaAbcVinc ORDER BY Descricao"
    Set TblVendaAbcVinc = AbreTabela.SqlSELECT(SQL)
    TblVendaAbcVinc.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        SQL = "SELECT Max(VendaAbcVinc.Registro) AS Registro FROM VendaAbcVinc"
        Set TblVendaAbcVinc = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblVendaAbcVinc("Registro")) Then
            TxtRegistro = "1"
        Else
            TxtRegistro = CStr(Val(TblVendaAbcVinc("Registro")) + 1)
        End If
        MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    Else
        If FocoPress = False Then
            SQL = "SELECT Max(VendaAbcVinc.Registro) AS Registro FROM VendaAbcVinc"
            Set TblVendaAbcVinc = AbreTabela.SqlSELECT(SQL)
            TxtRegistro = TblVendaAbcVinc("Registro")
        End If
        FocoPress = False
    End If
    Set TblVendaAbcVinc = Nothing
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True: FocoPress = True
        Set Foco = Me.TxtRegistro
        FrmGridVendaAbcVinc.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtRegistro = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtRegistro = "" Then Exit Sub
    MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    If TxtUsuario = "" Then TxtUsuario = UsuarioOracle
    SQL = "SELECT Registro FROM VendaAbcVinc WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblVendaAbcVinc = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaAbcVinc.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção ! ! !"
            Limpa_Campos
            TxtRegistro.SetFocus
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção ! ! !"
            TxtRegistro.SetFocus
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescricao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
End Sub
Private Sub TxtUsuario_GotFocus()
    If TxtRegistro <> "" And TxtUsuario = "" Then TxtUsuario = UsuarioOracle
    TxtUsuario.SelStart = 0
    TxtUsuario.SelLength = Len(TxtUsuario)
    TxtUsuario.BackColor = &H80000016
End Sub
Private Sub TxtUsuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUsuario_KeyPress(KeyAscii As Integer)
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
Private Sub TxtUsuario_LostFocus()
    TxtUsuario.BackColor = &H80000005
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
'*********************************************************************************************************************************
Private Sub TxtData_GotFocus()
    If TxtRegistro <> "" And TxtData = "" Then TxtData = TblWorkEmp("Data")
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "-" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtData_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
End Sub
'*********************************************************************************************************************************
Private Sub TxtValidade_GotFocus()
    If TxtRegistro <> "" And TxtValidade = "" Then TxtValidade = "31/12/2099"
    TxtValidade.SelStart = 0
    TxtValidade.SelLength = Len(TxtValidade)
End Sub
Private Sub TxtValidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdItem(0).SetFocus: Exit Sub
    If KeyAscii = 27 Then
        CmdImpCancel.SetFocus
        Exit Sub
    End If
    If Chr(KeyAscii) = "-" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
End Sub
Private Sub TxtValidade_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtValidade: Mascara: TxtValidade = MascRet
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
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
    FraItemBase.Left = 500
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
    FraItemBotao.Width = 950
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
End Sub
Private Sub ScrollItem_Change()
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    FraItemNavega.Left = -ScrollItem.Value
    FraItemDados.Left = -ScrollItem.Value
End Sub
'*********************************************************************************************************************************
'************************************************** ITEM *************************************************************************
'*********************************************************************************************************************************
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
   If Index = 2 Then
        For A = 0 To 4
           TxtGridItem(A) = ""
        Next A
        Msg = MsgBox("Deseja gerar os Sub-Itens desta Relação de Produtos ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            '****************************************************************************************************************************
            SQL = "SELECT Produto FROM  VendaAbcVincItemTmp" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TblCons.MoveFirst
               While Not (TblCons.EOF)
                    SQL = "INSERT INTO VendaAbcVincItemTmp (" + Chr(13)
                    SQL = SQL + " Registro" + ", " + Chr(13)
                    SQL = SQL + " Produto" + ") " + Chr(13)
                    SQL = SQL + " SELECT " + MSqlStr(TxtRegistro) + ",Codigo FROM CadProduto" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " Vinculo " + Vinculo_Codigo(TblCons("Produto"), "CadProduto") + Chr(13)
                    SQL = SQL + " MINUS" + Chr(13)
                    SQL = SQL + " SELECT " + MSqlStr(TxtRegistro) + ",Produto FROM VendaAbcVincItemTmp"
                    AbreTabela.SqlSELECT (SQL)
                   TblCons.MoveNext
               Wend
            End If
            Set TblCons = Nothing
            '****************************************************************************************************************************
            Screen.MousePointer = 0
            '****************************************************************************************************************************
            GoTo 1000
        End If
    End If

    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then TxtGridItem(0).SetFocus: Exit Sub
    If TxtGridItem(1) = "" Then TxtGridItem(1).SetFocus: Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção ! ! !"
        Exit Sub
    End If
       '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaAbcVincItemTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Produto = " + AspTip + TxtGridItem(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO VendaAbcVincItemTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Quantidade" + ", " + Chr(13)
        SQL = SQL + "Praticado" + ", " + Chr(13)
        SQL = SQL + "Custo" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
        If MVal(TxtGridItem(2)) <> 0 Then
            SQL = SQL + MSqlNum(TxtGridItem(2)) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtGridItem(3)) + ", " + Chr(13)
            SQL = SQL + MSqlNum(TxtGridItem(4)) + ") "
        Else
            SQL = SQL + MSqlStr("") + ", " + Chr(13)
            SQL = SQL + MSqlStr("") + ", " + Chr(13)
            SQL = SQL + MSqlStr("") + ") "
        End If
        AbreTabela.SqlSELECT (SQL)
    End If
1000
    '****************************************************************************************************************************
    DisplayItem
    '****************************************************************************************************************************
    For A = 0 To 4
        TxtGridItem(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub DisplayItem()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " VendaAbcVincItemTmp.Produto AS " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Nomecomplementar AS " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " VendaAbcVincItemTmp.Quantidade AS " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " VendaAbcVincItemTmp.Praticado AS " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " VendaAbcVincItemTmp.Custo AS " + DBGridItem.Columns(4).DataField + "  " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " VendaAbcVincItemTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaAbcVincItemTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY VendaAbcVincItemTmp.Produto"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaAbcVincItem.Close
    On Error GoTo 0
    TblGridVendaAbcVincItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridVendaAbcVincItem
    If Not (TblGridVendaAbcVincItem.EOF) Then TblGridVendaAbcVincItem.MoveLast
End Sub
Private Sub CmdItemFirst_Click()
    If Not (TblGridVendaAbcVincItem.EOF) Then TblGridVendaAbcVincItem.MoveFirst
    CmdItemFirst.SetFocus
End Sub
Private Sub CmdItemPrevious_Click()
    If Not TblGridVendaAbcVincItem.BOF Then TblGridVendaAbcVincItem.MovePrevious
    If DBGridItem.Row < 0 Then TblGridVendaAbcVincItem.MoveFirst
    CmdItemPrevious.SetFocus
End Sub
Private Sub CmdItemNext_Click()
    If Not TblGridVendaAbcVincItem.EOF Then TblGridVendaAbcVincItem.MoveNext
    If DBGridItem.Row < 0 Then TblGridVendaAbcVincItem.MoveLast
    CmdItemNext.SetFocus
End Sub
Private Sub CmdItemLast_Click()
    If Not (TblGridVendaAbcVincItem.EOF) Then TblGridVendaAbcVincItem.MoveLast
    CmdItemLast.SetFocus
End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 4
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
        If Index = 0 And TxtGridItem(0) = "" Then Botao_Gravar: Exit Sub
        If Index = 4 And TxtGridItem(0) <> "" Then CmdItem(0).SetFocus: Exit Sub
        If Index = 0 Then
            TxtGridItem(2).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(4) As String
    Masc(0) = "#####-#"                 'Produto
    Masc(1) = ""                        'Nomecomplementar
    Masc(2) = "999999999#"              'Quantidade
    Masc(3) = "999999#.##"              'Praticado
    Masc(4) = "999999#.####"            'Custo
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
            SQL = SQL + " VendaAbcVincItemTmp.Produto AS " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Nomecomplementar AS " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " VendaAbcVincItemTmp.Quantidade AS " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " VendaAbcVincItemTmp.Praticado AS " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " VendaAbcVincItemTmp.Custo AS " + DBGridItem.Columns(4).DataField + "  " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " VendaAbcVincItemTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " VendaAbcVincItemTmp.Produto = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND  VendaAbcVincItemTmp.Produto = " + AspTip + TxtGridItem(Index) + AspTip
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
                SQL = "SELECT Nomecomplementar From CadProduto " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridItem(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbInformation, "Atenção ! ! !"
                    TxtGridItem(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridItem(Index + 1) = TblCons("Nomecomplementar")
                End If
            End If
            Set TblCons = Nothing
        End If
        If Index = 2 Then
            If MVal(TxtGridItem(2)) <> 0 Then
               TxtGridItem(3) = VerificarPrecoVenda(TxtGridItem(0), TblWorkEmp("Empresa"), TblWorkEmp("Data"))
               TxtGridItem(4) = VerificarCusto("CustoFinal", TxtGridItem(0), TblWorkEmp("Empresa"), TblWorkEmp("Data"))
            Else
               TxtGridItem(2) = ""
               TxtGridItem(3) = ""
               TxtGridItem(4) = ""
               CmdItem(0).SetFocus: Exit Sub
            End If
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
