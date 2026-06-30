VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCadFornecedor 
   Caption         =   "Cadastro de Fornecedores"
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
   Icon            =   "frmcadfornecedor.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSCommand Gravar 
      Height          =   495
      Left            =   120
      TabIndex        =   178
      Top             =   5670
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
      Left            =   180
      TabIndex        =   179
      Top             =   5760
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   635
      _StockProps     =   78
      AutoSize        =   2
      Picture         =   "frmcadfornecedor.frx":030A
   End
   Begin Threed.SSCommand Anterior 
      Height          =   360
      Left            =   540
      TabIndex        =   180
      Top             =   5760
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   635
      _StockProps     =   78
      AutoSize        =   2
      Picture         =   "frmcadfornecedor.frx":0A5C
   End
   Begin MSComctlLib.Slider Navega 
      Height          =   390
      Left            =   900
      TabIndex        =   181
      Top             =   5760
      Width           =   2955
      _ExtentX        =   5212
      _ExtentY        =   688
      _Version        =   393216
      TickStyle       =   3
   End
   Begin Threed.SSCommand Proximo 
      Height          =   360
      Left            =   3960
      TabIndex        =   182
      Top             =   5760
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   635
      _StockProps     =   78
      AutoSize        =   2
      Picture         =   "frmcadfornecedor.frx":11AE
   End
   Begin Threed.SSCommand Ultimo 
      Height          =   360
      Left            =   4320
      TabIndex        =   183
      Top             =   5760
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   635
      _StockProps     =   78
      AutoSize        =   2
      Picture         =   "frmcadfornecedor.frx":1900
   End
   Begin Threed.SSCommand CmdAtualizar 
      Height          =   360
      Left            =   4680
      TabIndex        =   184
      Top             =   5760
      Visible         =   0   'False
      Width           =   360
      _Version        =   65536
      _ExtentX        =   1667
      _ExtentY        =   1482
      _StockProps     =   78
      Picture         =   "frmcadfornecedor.frx":2052
   End
   Begin VB.OptionButton OptCodigo 
      Caption         =   "Código"
      Height          =   195
      Left            =   5475
      TabIndex        =   185
      Top             =   5820
      Value           =   -1  'True
      Width           =   855
   End
   Begin VB.OptionButton OptNome 
      Caption         =   "Razão Social"
      Height          =   195
      Left            =   6690
      TabIndex        =   186
      Top             =   5820
      Width           =   1485
   End
   Begin MSComctlLib.ImageList ImlOpcoes 
      Left            =   90
      Top             =   5790
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   10
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":25EC
            Key             =   "IMG1"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":2908
            Key             =   "IMG2"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":2C24
            Key             =   "IMG3"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":2F40
            Key             =   "IMG4"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":381C
            Key             =   "IMG5"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":3B38
            Key             =   "IMG6"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":3F8C
            Key             =   "IMG7"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":43E0
            Key             =   "IMG8"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":46FC
            Key             =   "IMG9"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmcadfornecedor.frx":4FD8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   189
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
         NumButtons      =   12
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageKey        =   "IMG1"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdExcluir"
            Object.ToolTipText     =   "Excluir"
            ImageKey        =   "IMG2"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageKey        =   "IMG3"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageKey        =   "IMG4"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdConsultar"
            Object.ToolTipText     =   "Consultar"
            ImageKey        =   "IMG5"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageKey        =   "IMG6"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageKey        =   "IMG7"
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdTipo"
            Object.ToolTipText     =   "Tipos de Fornecedores"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageKey        =   "IMG8"
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Frame Frame3 
      Height          =   5955
      Left            =   60
      TabIndex        =   0
      Top             =   360
      Width           =   11355
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4785
         Left            =   240
         TabIndex        =   1
         Top             =   270
         Width           =   10875
         _ExtentX        =   19182
         _ExtentY        =   8440
         _Version        =   393216
         Style           =   1
         Tabs            =   7
         TabsPerRow      =   7
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "        Cadastro       "
         TabPicture(0)   =   "frmcadfornecedor.frx":52F2
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "LblNavegacao(3)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "CmdOkEfetivar(3)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Frame1"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).ControlCount=   3
         TabCaption(1)   =   "Contatos/Telefones"
         TabPicture(1)   =   "frmcadfornecedor.frx":530E
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "LblNavegacao(0)"
         Tab(1).Control(1)=   "CmdOkEfetivar(0)"
         Tab(1).Control(2)=   "Frame2"
         Tab(1).ControlCount=   3
         TabCaption(2)   =   "    Representante   "
         TabPicture(2)   =   "frmcadfornecedor.frx":532A
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "LblNavegacao(1)"
         Tab(2).Control(1)=   "CmdOkEfetivar(1)"
         Tab(2).Control(2)=   "Frame4"
         Tab(2).ControlCount=   3
         TabCaption(3)   =   "Classificações   Comerciais"
         TabPicture(3)   =   "frmcadfornecedor.frx":5346
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "LblNavegacao(2)"
         Tab(3).Control(1)=   "CmdOkEfetivar(2)"
         Tab(3).Control(2)=   "Frame5"
         Tab(3).ControlCount=   3
         TabCaption(4)   =   "Contábeis"
         TabPicture(4)   =   "frmcadfornecedor.frx":5362
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "LblNavegacao(4)"
         Tab(4).Control(1)=   "LblNavegacao(5)"
         Tab(4).Control(2)=   "CmdOkEfetivar(5)"
         Tab(4).Control(3)=   "CmdOkEfetivar(4)"
         Tab(4).Control(4)=   "Frame6"
         Tab(4).ControlCount=   5
         TabCaption(5)   =   "Dados Bancário"
         TabPicture(5)   =   "frmcadfornecedor.frx":537E
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "LblNavegacao(6)"
         Tab(5).Control(1)=   "CmdOkEfetivar(6)"
         Tab(5).Control(2)=   "Frame8"
         Tab(5).ControlCount=   3
         TabCaption(6)   =   "Contatos Diversos"
         TabPicture(6)   =   "frmcadfornecedor.frx":539A
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "LblNavegacao(7)"
         Tab(6).Control(1)=   "CmdOkEfetivar(7)"
         Tab(6).Control(2)=   "FraContatoPrincipal"
         Tab(6).ControlCount=   3
         Begin VB.Frame FraContatoPrincipal 
            Caption         =   "FraContatoPrincipal"
            Height          =   3105
            Left            =   -74850
            TabIndex        =   155
            Top             =   690
            Width           =   10500
            Begin VB.Frame FraContato 
               Caption         =   "FraContato"
               Height          =   2800
               Left            =   100
               TabIndex        =   156
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollContato 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2700
                  Max             =   6010
                  SmallChange     =   600
                  TabIndex        =   161
                  Top             =   2340
                  Width           =   7400
               End
               Begin VB.Frame FraContatoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   157
                  Top             =   2300
                  Width           =   1300
                  Begin Threed.SSCommand CmdContato 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   158
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "frmcadfornecedor.frx":53B6
                  End
                  Begin Threed.SSCommand CmdContato 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   159
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "frmcadfornecedor.frx":56D0
                  End
                  Begin Threed.SSCommand CmdContato 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   160
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "frmcadfornecedor.frx":582A
                  End
               End
               Begin VB.Frame FraContatoBase 
                  Caption         =   "FraContatoBase"
                  Height          =   2100
                  Left            =   680
                  TabIndex        =   162
                  Top             =   120
                  Width           =   9500
                  Begin VB.Frame FraContatoNavega 
                     Caption         =   "FraContatoNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   163
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridContato 
                        Bindings        =   "frmcadfornecedor.frx":5DC4
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   164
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
                        ColumnCount     =   6
                        BeginProperty Column00 
                           DataField       =   "Sequencia"
                           Caption         =   "Seq "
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
                           DataField       =   "Funcao"
                           Caption         =   "Função"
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
                           DataField       =   "Fone"
                           Caption         =   "Fone"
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
                        BeginProperty Column04 
                           DataField       =   "Celular"
                           Caption         =   "Celular"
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
                        BeginProperty Column05 
                           DataField       =   "Email"
                           Caption         =   "Email"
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
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4004,788
                           EndProperty
                           BeginProperty Column02 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1995,024
                           EndProperty
                           BeginProperty Column03 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1500,095
                           EndProperty
                           BeginProperty Column04 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1500,095
                           EndProperty
                           BeginProperty Column05 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   7994,835
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraContatoDados 
                     Caption         =   "                                                                                           FraContatoDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   165
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridContato 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1785
                        MaxLength       =   80
                        TabIndex        =   171
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridContato 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        MaxLength       =   15
                        TabIndex        =   170
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridContato 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        MaxLength       =   15
                        TabIndex        =   169
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridContato 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        MaxLength       =   20
                        TabIndex        =   168
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridContato 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        MaxLength       =   50
                        TabIndex        =   167
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridContato 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   166
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdContatoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "frmcadfornecedor.frx":5DDC
                  Style           =   1  'Graphical
                  TabIndex        =   172
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdContatoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "frmcadfornecedor.frx":66A6
                  Style           =   1  'Graphical
                  TabIndex        =   173
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdContatoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "frmcadfornecedor.frx":6F70
                  Style           =   1  'Graphical
                  TabIndex        =   174
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdContatoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "frmcadfornecedor.frx":783A
                  Style           =   1  'Graphical
                  TabIndex        =   175
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin MSComctlLib.Slider CmdContatoScroll 
                  Height          =   1335
                  Left            =   450
                  TabIndex        =   176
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
         Begin VB.Frame Frame8 
            Height          =   3300
            Left            =   -74900
            TabIndex        =   126
            Top             =   400
            Width           =   10600
            Begin Threed.SSFrame FraFisica 
               Height          =   1155
               Left            =   50
               TabIndex        =   140
               Top             =   1740
               Width           =   10500
               _Version        =   65536
               _ExtentX        =   18521
               _ExtentY        =   2037
               _StockProps     =   14
               Caption         =   "Conta Física"
               ForeColor       =   128
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Begin VB.TextBox TxtSpbBanco 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   90
                  MaxLength       =   3
                  TabIndex        =   142
                  Top             =   400
                  Width           =   400
               End
               Begin VB.TextBox TxtSpbAgencia 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   540
                  MaxLength       =   7
                  TabIndex        =   144
                  Top             =   400
                  Width           =   855
               End
               Begin VB.TextBox TxtSpbCnpjCpf 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3600
                  MaxLength       =   18
                  TabIndex        =   148
                  Top             =   400
                  Width           =   2183
               End
               Begin VB.TextBox TxtSpbNome 
                  Height          =   285
                  Left            =   5820
                  MaxLength       =   50
                  TabIndex        =   150
                  Top             =   400
                  Width           =   4600
               End
               Begin VB.TextBox TxtSpbContaTipo 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3240
                  MaxLength       =   20
                  TabIndex        =   152
                  ToolTipText     =   "01-Crédito C/C   03-DOC /TED  [05-Crédito Poupança    10-OP a disposição"
                  Top             =   700
                  Width           =   2600
               End
               Begin VB.TextBox TxtSpbContaId 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   8430
                  MaxLength       =   20
                  TabIndex        =   154
                  Top             =   700
                  Width           =   2000
               End
               Begin VB.TextBox TxtSpbConta 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1440
                  MaxLength       =   15
                  TabIndex        =   146
                  Top             =   400
                  Width           =   2115
               End
               Begin VB.Label Label16 
                  AutoSize        =   -1  'True
                  Caption         =   "&Bco:"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   141
                  Top             =   210
                  Width           =   330
               End
               Begin VB.Label Label15 
                  AutoSize        =   -1  'True
                  Caption         =   "&Agência :"
                  Height          =   210
                  Left            =   660
                  TabIndex        =   143
                  Top             =   210
                  Width           =   690
               End
               Begin VB.Label Label13 
                  AutoSize        =   -1  'True
                  Caption         =   "&Conta :"
                  Height          =   210
                  Left            =   1500
                  TabIndex        =   145
                  Top             =   210
                  Width           =   510
               End
               Begin VB.Label Label12 
                  AutoSize        =   -1  'True
                  Caption         =   "&CPF :"
                  Height          =   210
                  Left            =   3690
                  TabIndex        =   147
                  Top             =   180
                  Width           =   375
               End
               Begin VB.Label Label11 
                  AutoSize        =   -1  'True
                  Caption         =   "&Nome"
                  Height          =   210
                  Left            =   5850
                  TabIndex        =   149
                  Top             =   210
                  Width           =   405
               End
               Begin VB.Label Label4 
                  AutoSize        =   -1  'True
                  Caption         =   "&Conta Tipo :"
                  Height          =   210
                  Left            =   1830
                  TabIndex        =   151
                  Top             =   720
                  Width           =   855
               End
               Begin VB.Label Label10 
                  AutoSize        =   -1  'True
                  Caption         =   "&Conta Identificação :"
                  Height          =   210
                  Left            =   6810
                  TabIndex        =   153
                  Top             =   720
                  Width           =   1470
               End
            End
            Begin Threed.SSFrame FraJuridica 
               Height          =   765
               Left            =   50
               TabIndex        =   127
               Top             =   270
               Width           =   10500
               _Version        =   65536
               _ExtentX        =   18521
               _ExtentY        =   1349
               _StockProps     =   14
               Caption         =   "Conta Juridica"
               ForeColor       =   128
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Begin VB.TextBox TxtOpBanco 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   90
                  MaxLength       =   3
                  TabIndex        =   129
                  Top             =   400
                  Width           =   400
               End
               Begin VB.TextBox TxtOpAgencia 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   540
                  MaxLength       =   7
                  TabIndex        =   131
                  Top             =   400
                  Width           =   855
               End
               Begin VB.TextBox TxtOpConta 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1440
                  MaxLength       =   15
                  TabIndex        =   133
                  Top             =   400
                  Width           =   2115
               End
               Begin VB.TextBox TxtOpCnpjCpf 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3600
                  MaxLength       =   18
                  TabIndex        =   135
                  Top             =   400
                  Width           =   2183
               End
               Begin VB.TextBox TxtOpContaTipo 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   5820
                  MaxLength       =   20
                  TabIndex        =   137
                  ToolTipText     =   "01-Crédito C/C   03-DOC /TED  [05-Crédito Poupança    10-OP a disposição"
                  Top             =   400
                  Width           =   2600
               End
               Begin VB.TextBox TxtOpContaId 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   8430
                  MaxLength       =   20
                  TabIndex        =   139
                  Top             =   400
                  Width           =   2000
               End
               Begin VB.Label Label22 
                  AutoSize        =   -1  'True
                  Caption         =   "&Bco :"
                  Height          =   210
                  Left            =   135
                  TabIndex        =   128
                  Top             =   210
                  Width           =   375
               End
               Begin VB.Label Label21 
                  AutoSize        =   -1  'True
                  Caption         =   "&Agência :"
                  Height          =   210
                  Left            =   630
                  TabIndex        =   130
                  Top             =   210
                  Width           =   690
               End
               Begin VB.Label Label20 
                  AutoSize        =   -1  'True
                  Caption         =   "&Conta :"
                  Height          =   210
                  Left            =   1500
                  TabIndex        =   132
                  Top             =   210
                  Width           =   510
               End
               Begin VB.Label Label19 
                  AutoSize        =   -1  'True
                  Caption         =   "&CNPJ :"
                  Height          =   210
                  Left            =   3660
                  TabIndex        =   134
                  Top             =   210
                  Width           =   465
               End
               Begin VB.Label Label18 
                  AutoSize        =   -1  'True
                  Caption         =   "&Conta Tipo :"
                  Height          =   210
                  Left            =   5820
                  TabIndex        =   136
                  Top             =   180
                  Width           =   855
               End
               Begin VB.Label Label17 
                  AutoSize        =   -1  'True
                  Caption         =   "&Conta Identificação :"
                  Height          =   210
                  Left            =   8460
                  TabIndex        =   138
                  Top             =   180
                  Width           =   1470
               End
            End
         End
         Begin VB.Frame Frame6 
            Height          =   3300
            Left            =   -74900
            TabIndex        =   105
            Top             =   400
            Width           =   10600
            Begin VB.TextBox TxtContaContabil 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   5
               TabIndex        =   107
               Top             =   400
               Width           =   700
            End
            Begin VB.TextBox TxtTipoPagamento 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   3
               TabIndex        =   109
               Top             =   1800
               Width           =   555
            End
            Begin VB.Frame Frame7 
               Caption         =   "Crédito:"
               Height          =   2100
               Left            =   6480
               TabIndex        =   111
               Top             =   930
               Width           =   3045
               Begin VB.TextBox TxtTipoSimples 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   2520
                  MaxLength       =   1
                  TabIndex        =   125
                  ToolTipText     =   "(N)acional   (E)stadual   (A)mbos   -  Em Branco não é Empresa Simples "
                  Top             =   1530
                  Width           =   345
               End
               Begin VB.TextBox TxtCreditoBaseCofins 
                  Alignment       =   1  'Right Justify
                  Height          =   285
                  Left            =   2100
                  MaxLength       =   15
                  TabIndex        =   123
                  Top             =   930
                  Width           =   840
               End
               Begin VB.TextBox TxtCreditoBasePis 
                  Alignment       =   1  'Right Justify
                  Height          =   285
                  Left            =   2100
                  MaxLength       =   15
                  TabIndex        =   121
                  Top             =   630
                  Width           =   840
               End
               Begin VB.TextBox TxtCreditoCofins 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   2670
                  MaxLength       =   1
                  TabIndex        =   119
                  ToolTipText     =   "Deixar em Branco quando não houver direito"
                  Top             =   200
                  Width           =   270
               End
               Begin VB.TextBox TxtCreditoPis 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1830
                  MaxLength       =   1
                  TabIndex        =   117
                  ToolTipText     =   "Deixar em Branco quando não houver direito "
                  Top             =   200
                  Width           =   270
               End
               Begin VB.TextBox TxtCreditoIpi 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1140
                  MaxLength       =   1
                  TabIndex        =   115
                  Top             =   200
                  Width           =   270
               End
               Begin VB.TextBox TxtCreditoIcms 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   570
                  MaxLength       =   1
                  TabIndex        =   113
                  Top             =   200
                  Width           =   270
               End
               Begin VB.Label Label26 
                  AutoSize        =   -1  'True
                  Caption         =   "&Tipo Simples:"
                  Height          =   210
                  Left            =   180
                  TabIndex        =   124
                  Top             =   1530
                  Width           =   945
               End
               Begin VB.Line Line2 
                  BorderColor     =   &H00FFFFFF&
                  X1              =   0
                  X2              =   3030
                  Y1              =   1380
                  Y2              =   1380
               End
               Begin VB.Line Line1 
                  BorderColor     =   &H80000003&
                  X1              =   0
                  X2              =   3030
                  Y1              =   1350
                  Y2              =   1350
               End
               Begin VB.Label Label24 
                  AutoSize        =   -1  'True
                  Caption         =   "Percentual Base Cofins :"
                  Height          =   210
                  Left            =   120
                  TabIndex        =   122
                  Top             =   930
                  Width           =   1785
               End
               Begin VB.Label Label23 
                  AutoSize        =   -1  'True
                  Caption         =   "Percentual Base Pis :"
                  Height          =   210
                  Left            =   120
                  TabIndex        =   120
                  Top             =   630
                  Width           =   1530
               End
               Begin VB.Label LabelCofins 
                  AutoSize        =   -1  'True
                  Caption         =   "&Cofins:"
                  Height          =   210
                  Left            =   2130
                  TabIndex        =   118
                  Top             =   195
                  Width           =   510
               End
               Begin VB.Label LabelPis 
                  AutoSize        =   -1  'True
                  Caption         =   "&Pis:"
                  Height          =   210
                  Left            =   1500
                  TabIndex        =   116
                  Top             =   195
                  Width           =   255
               End
               Begin VB.Label LabelIpi 
                  AutoSize        =   -1  'True
                  Caption         =   "&Ipi:"
                  Height          =   210
                  Left            =   900
                  TabIndex        =   114
                  Top             =   195
                  Width           =   195
               End
               Begin VB.Label LabelIcms 
                  AutoSize        =   -1  'True
                  Caption         =   "&Icms:"
                  Height          =   210
                  Left            =   105
                  TabIndex        =   112
                  Top             =   195
                  Width           =   375
               End
            End
            Begin VB.Label LblContaContabilDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   1980
               TabIndex        =   196
               Top             =   420
               Width           =   4170
            End
            Begin VB.Label LblContaContabil 
               AutoSize        =   -1  'True
               Caption         =   "&Contabil :"
               Height          =   210
               Left            =   150
               TabIndex        =   106
               Top             =   405
               Width           =   660
            End
            Begin VB.Label LblTipoPagamentoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   1800
               TabIndex        =   110
               Top             =   1800
               Width           =   4380
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo Pgto:"
               Height          =   210
               Left            =   150
               TabIndex        =   108
               Top             =   1800
               Width           =   705
            End
         End
         Begin VB.Frame Frame5 
            Height          =   3300
            Left            =   -74900
            TabIndex        =   71
            Top             =   400
            Width           =   10600
            Begin VB.TextBox TxtCrossDock 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   10170
               MaxLength       =   1
               TabIndex        =   103
               Top             =   2820
               Width           =   270
            End
            Begin VB.TextBox TxtCondicaoPadrao 
               Height          =   285
               Left            =   1500
               MaxLength       =   50
               TabIndex        =   101
               Top             =   2850
               Width           =   7155
            End
            Begin VB.TextBox TxtCatAtendimento 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8400
               MaxLength       =   1
               TabIndex        =   87
               Top             =   630
               Width           =   270
            End
            Begin VB.TextBox TxtCatPagamento 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8400
               MaxLength       =   1
               TabIndex        =   89
               Top             =   915
               Width           =   270
            End
            Begin VB.TextBox TxtCatDisponibilidade 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8400
               MaxLength       =   1
               TabIndex        =   91
               Top             =   1215
               Width           =   270
            End
            Begin VB.TextBox TxtCatNecessario 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8400
               MaxLength       =   1
               TabIndex        =   93
               Top             =   1500
               Width           =   270
            End
            Begin VB.TextBox TxtCatOutro 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8400
               MaxLength       =   1
               TabIndex        =   95
               Top             =   1785
               Width           =   270
            End
            Begin VB.TextBox TxtCategoria 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   285
               Left            =   8400
               MaxLength       =   1
               TabIndex        =   97
               Top             =   2085
               Width           =   270
            End
            Begin VB.TextBox TxtAtivo 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8400
               MaxLength       =   1
               TabIndex        =   99
               Top             =   2370
               Width           =   270
            End
            Begin VB.TextBox TxtCatEntrPrazo 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   73
               Top             =   600
               Width           =   270
            End
            Begin VB.TextBox TxtCatConformidade 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   75
               Top             =   885
               Width           =   270
            End
            Begin VB.TextBox TxtCatPreco 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   77
               Top             =   1185
               Width           =   270
            End
            Begin VB.TextBox TxtCatQualidade 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   79
               Top             =   1470
               Width           =   270
            End
            Begin VB.TextBox TxtCatUnico 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   81
               Top             =   1755
               Width           =   270
            End
            Begin VB.TextBox TxtCatPosVenda 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   83
               Top             =   2055
               Width           =   270
            End
            Begin VB.TextBox TxtCatIso 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   85
               Top             =   2340
               Width           =   270
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               Caption         =   "Cross Dock :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00800000&
               Height          =   210
               Left            =   9030
               TabIndex        =   102
               Top             =   2850
               Width           =   1050
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "&Condições :"
               Height          =   210
               Left            =   150
               TabIndex        =   100
               Top             =   2850
               Width           =   855
            End
            Begin VB.Label LblCatAtendimento 
               AutoSize        =   -1  'True
               Caption         =   "Atendimento :"
               Height          =   210
               Left            =   7005
               TabIndex        =   86
               Top             =   630
               Width           =   990
            End
            Begin VB.Label LblCatPagamento 
               AutoSize        =   -1  'True
               Caption         =   "Pagamento :"
               Height          =   210
               Left            =   7005
               TabIndex        =   88
               Top             =   915
               Width           =   885
            End
            Begin VB.Label LblCatDisponibilidade 
               AutoSize        =   -1  'True
               Caption         =   "Disponibilidade :"
               Height          =   210
               Left            =   7005
               TabIndex        =   90
               Top             =   1215
               Width           =   1155
            End
            Begin VB.Label LblCatNecessario 
               AutoSize        =   -1  'True
               Caption         =   "Necessário :"
               Height          =   210
               Left            =   7005
               TabIndex        =   92
               Top             =   1500
               Width           =   915
            End
            Begin VB.Label LblCatOutro 
               AutoSize        =   -1  'True
               Caption         =   "Outros :"
               Height          =   210
               Left            =   7005
               TabIndex        =   94
               Top             =   1785
               Width           =   585
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Categoria :"
               ForeColor       =   &H00004000&
               Height          =   210
               Left            =   7005
               TabIndex        =   96
               Top             =   2085
               Width           =   780
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Ativo:"
               ForeColor       =   &H00000080&
               Height          =   210
               Left            =   7005
               TabIndex        =   98
               Top             =   2370
               Width           =   420
            End
            Begin VB.Label LblCatEntrPrazo 
               AutoSize        =   -1  'True
               Caption         =   "Entr.Prazo :"
               Height          =   210
               Left            =   150
               TabIndex        =   72
               Top             =   600
               Width           =   840
            End
            Begin VB.Label LblCatConformidade 
               AutoSize        =   -1  'True
               Caption         =   "Conformidade :"
               Height          =   210
               Left            =   150
               TabIndex        =   74
               Top             =   885
               Width           =   1095
            End
            Begin VB.Label LblCatPreco 
               AutoSize        =   -1  'True
               Caption         =   "Preço :"
               Height          =   210
               Left            =   150
               TabIndex        =   76
               Top             =   1185
               Width           =   510
            End
            Begin VB.Label LblCatQualidade 
               AutoSize        =   -1  'True
               Caption         =   "Qualidade :"
               Height          =   210
               Left            =   150
               TabIndex        =   78
               Top             =   1470
               Width           =   810
            End
            Begin VB.Label LblCatUnico 
               AutoSize        =   -1  'True
               Caption         =   "Único :"
               Height          =   210
               Left            =   150
               TabIndex        =   80
               Top             =   1755
               Width           =   495
            End
            Begin VB.Label LblCatPosVenda 
               AutoSize        =   -1  'True
               Caption         =   "Pós Venda :"
               Height          =   210
               Left            =   150
               TabIndex        =   82
               Top             =   2055
               Width           =   885
            End
            Begin VB.Label LblCatIso 
               AutoSize        =   -1  'True
               Caption         =   "ISO :"
               Height          =   210
               Left            =   150
               TabIndex        =   84
               Top             =   2340
               Width           =   345
            End
         End
         Begin VB.Frame Frame4 
            Height          =   3300
            Left            =   -74900
            TabIndex        =   46
            Top             =   400
            Width           =   10600
            Begin VB.TextBox TxtRepNumero 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   7420
               MaxLength       =   6
               TabIndex        =   54
               Top             =   1000
               Width           =   960
            End
            Begin VB.TextBox TxtRepresentante 
               Height          =   285
               Left            =   1200
               MaxLength       =   50
               TabIndex        =   48
               Top             =   400
               Width           =   7180
            End
            Begin VB.TextBox TxtRepEMail 
               Height          =   285
               Left            =   1200
               MaxLength       =   50
               TabIndex        =   69
               Top             =   2800
               Width           =   7155
            End
            Begin VB.TextBox TxtRepBairro 
               Height          =   285
               Left            =   1200
               MaxLength       =   20
               TabIndex        =   56
               Top             =   1300
               Width           =   2415
            End
            Begin VB.TextBox TxtRepEndereco 
               Height          =   285
               Left            =   1200
               MaxLength       =   50
               TabIndex        =   53
               Top             =   1000
               Width           =   6195
            End
            Begin VB.TextBox TxtRepCep 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   8
               TabIndex        =   50
               Top             =   700
               Width           =   1023
            End
            Begin Threed.SSFrame SSFrame3 
               Height          =   1185
               Left            =   4140
               TabIndex        =   61
               Top             =   1600
               Width           =   3885
               _Version        =   65536
               _ExtentX        =   6853
               _ExtentY        =   2090
               _StockProps     =   14
               Caption         =   "Fones"
               ForeColor       =   128
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Begin VB.TextBox TxtRepFone2 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1950
                  MaxLength       =   15
                  TabIndex        =   63
                  Top             =   250
                  Width           =   1835
               End
               Begin VB.TextBox TxtRepFone1 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   60
                  MaxLength       =   15
                  TabIndex        =   62
                  Top             =   240
                  Width           =   1835
               End
               Begin VB.TextBox TxtRepCelular 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   80
                  MaxLength       =   15
                  TabIndex        =   65
                  Top             =   750
                  Width           =   1835
               End
               Begin VB.TextBox TxtRepFax 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1965
                  MaxLength       =   15
                  TabIndex        =   67
                  Top             =   750
                  Width           =   1835
               End
               Begin VB.Label LblRepCelular 
                  AutoSize        =   -1  'True
                  Caption         =   "Celular :"
                  Height          =   210
                  Left            =   105
                  TabIndex        =   64
                  Top             =   555
                  Width           =   585
               End
               Begin VB.Label LblRepFax 
                  AutoSize        =   -1  'True
                  Caption         =   "Fax :"
                  Height          =   210
                  Left            =   1965
                  TabIndex        =   66
                  Top             =   555
                  Width           =   360
               End
            End
            Begin Threed.SSFrame FraSenha 
               Height          =   1065
               Left            =   1200
               TabIndex        =   57
               Top             =   1605
               Width           =   1905
               _Version        =   65536
               _ExtentX        =   3360
               _ExtentY        =   1879
               _StockProps     =   14
               Caption         =   "Portal de Compras"
               ForeColor       =   128
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Begin VB.CheckBox ChkWeb 
                  Alignment       =   1  'Right Justify
                  Caption         =   "Cotação WEB :"
                  Height          =   225
                  Left            =   210
                  TabIndex        =   60
                  Top             =   720
                  Width           =   1545
               End
               Begin VB.TextBox TxtSenha 
                  Alignment       =   2  'Center
                  Height          =   225
                  IMEMode         =   3  'DISABLE
                  Left            =   930
                  MaxLength       =   4
                  PasswordChar    =   "*"
                  TabIndex        =   59
                  Top             =   330
                  Width           =   765
               End
               Begin VB.Label LblSenha 
                  AutoSize        =   -1  'True
                  Caption         =   "Senha:"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Left            =   210
                  TabIndex        =   58
                  Top             =   360
                  Width           =   510
               End
            End
            Begin VB.Label LblRepCep 
               Caption         =   "Cep:"
               Height          =   285
               Left            =   150
               TabIndex        =   49
               Top             =   700
               Width           =   465
            End
            Begin VB.Label Label1 
               Caption         =   "Nome:"
               Height          =   255
               Left            =   150
               TabIndex        =   47
               Top             =   400
               Width           =   765
            End
            Begin VB.Label LblRepEMail 
               AutoSize        =   -1  'True
               Caption         =   "EMail :"
               Height          =   210
               Left            =   150
               TabIndex        =   68
               Top             =   2805
               Width           =   450
            End
            Begin VB.Label LblRepBairro 
               AutoSize        =   -1  'True
               Caption         =   "Bairro :"
               Height          =   210
               Left            =   150
               TabIndex        =   55
               Top             =   1305
               Width           =   525
            End
            Begin VB.Label LblRepEndereco 
               AutoSize        =   -1  'True
               Caption         =   "Endereço :"
               Height          =   210
               Left            =   150
               TabIndex        =   52
               Top             =   1005
               Width           =   780
            End
            Begin VB.Label LblRepCepDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2250
               TabIndex        =   51
               Top             =   700
               Width           =   6130
            End
         End
         Begin VB.Frame Frame2 
            Height          =   3300
            Left            =   -74900
            TabIndex        =   32
            Top             =   400
            Width           =   10600
            Begin VB.TextBox TxtCelular 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   15
               TabIndex        =   38
               Top             =   1000
               Width           =   1835
            End
            Begin VB.TextBox TxtFax 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5000
               MaxLength       =   15
               TabIndex        =   40
               Top             =   1000
               Width           =   1835
            End
            Begin VB.TextBox TxtFone1 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   15
               TabIndex        =   34
               Top             =   700
               Width           =   1835
            End
            Begin VB.TextBox TxtFone2 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5000
               MaxLength       =   15
               TabIndex        =   36
               Top             =   700
               Width           =   1835
            End
            Begin VB.TextBox TxtObservacao 
               Height          =   1425
               Left            =   1200
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   44
               Top             =   1600
               Width           =   8025
            End
            Begin VB.TextBox TxtEMail 
               Height          =   285
               Left            =   1200
               MaxLength       =   50
               TabIndex        =   42
               Top             =   1300
               Width           =   8085
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "&Fax :"
               Height          =   210
               Left            =   4095
               TabIndex        =   39
               Top             =   1005
               Width           =   360
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "&Celular :"
               Height          =   210
               Left            =   150
               TabIndex        =   37
               Top             =   1005
               Width           =   585
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "&Fone2 :"
               Height          =   210
               Left            =   4095
               TabIndex        =   35
               Top             =   705
               Width           =   540
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Fone1 :"
               Height          =   210
               Left            =   150
               TabIndex        =   33
               Top             =   705
               Width           =   540
            End
            Begin VB.Label LblObservacao 
               AutoSize        =   -1  'True
               Caption         =   "&Contatos :"
               Height          =   210
               Left            =   150
               TabIndex        =   43
               Top             =   1605
               Width           =   735
            End
            Begin VB.Label LblEMail 
               AutoSize        =   -1  'True
               Caption         =   "E&Mail :"
               Height          =   210
               Left            =   150
               TabIndex        =   41
               Top             =   1305
               Width           =   450
            End
         End
         Begin VB.Frame Frame1 
            Height          =   3300
            Left            =   100
            TabIndex        =   2
            Top             =   400
            Width           =   10600
            Begin VB.TextBox TxtVinculo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1200
               MaxLength       =   7
               TabIndex        =   29
               Top             =   2750
               Width           =   842
            End
            Begin VB.TextBox TxtCNPJCPF 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   4410
               MaxLength       =   18
               TabIndex        =   8
               Top             =   300
               Width           =   2183
            End
            Begin VB.TextBox TxtIERG 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   7800
               MaxLength       =   18
               TabIndex        =   10
               Top             =   300
               Width           =   2183
            End
            Begin VB.TextBox TxtFisJur 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2910
               MaxLength       =   1
               TabIndex        =   6
               Top             =   300
               Width           =   235
            End
            Begin VB.TextBox TxtCadastro 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   7150
               MaxLength       =   10
               TabIndex        =   27
               Top             =   2400
               Width           =   1000
            End
            Begin VB.TextBox TxtBairro 
               Height          =   315
               Left            =   1200
               MaxLength       =   20
               TabIndex        =   25
               Top             =   2400
               Width           =   2415
            End
            Begin VB.TextBox TxtNumero 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   7150
               MaxLength       =   6
               TabIndex        =   23
               Top             =   2050
               Width           =   1020
            End
            Begin VB.TextBox TxtEndereco 
               Height          =   315
               Left            =   1200
               MaxLength       =   50
               TabIndex        =   22
               Top             =   2050
               Width           =   5895
            End
            Begin VB.TextBox TxtCep 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1200
               MaxLength       =   8
               TabIndex        =   19
               Top             =   1700
               Width           =   1023
            End
            Begin VB.TextBox TxtRazao 
               Height          =   315
               Left            =   1200
               MaxLength       =   70
               TabIndex        =   17
               Top             =   1350
               Width           =   7900
            End
            Begin VB.TextBox TxtNome 
               Height          =   315
               Left            =   1200
               MaxLength       =   30
               TabIndex        =   12
               Top             =   650
               Width           =   3630
            End
            Begin VB.TextBox TxtTipo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1200
               MaxLength       =   2
               TabIndex        =   14
               Top             =   1000
               Width           =   400
            End
            Begin VB.TextBox TxtCodigo 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1200
               MaxLength       =   7
               TabIndex        =   4
               Top             =   300
               Width           =   907
            End
            Begin Crystal.CrystalReport Imprimir 
               Left            =   10950
               Top             =   90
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
            Begin VB.Label LblCNPJCPF 
               AutoSize        =   -1  'True
               Caption         =   "CNP&J/CPF :"
               Height          =   210
               Left            =   3450
               TabIndex        =   7
               Top             =   300
               Width           =   795
            End
            Begin VB.Label LblIERG 
               AutoSize        =   -1  'True
               Caption         =   "I.Est/RG :"
               Height          =   210
               Left            =   6960
               TabIndex        =   9
               Top             =   300
               Width           =   660
            End
            Begin VB.Label LblFisJur 
               AutoSize        =   -1  'True
               Caption         =   "&Fis/Jur :"
               Height          =   210
               Left            =   2325
               TabIndex        =   5
               Top             =   300
               Width           =   570
            End
            Begin VB.Label LblCadastro 
               AutoSize        =   -1  'True
               Caption         =   "Cadastro :"
               Height          =   210
               Left            =   6120
               TabIndex        =   26
               Top             =   2400
               Width           =   750
            End
            Begin VB.Label LblBairro 
               AutoSize        =   -1  'True
               Caption         =   "&Bairro :"
               Height          =   210
               Left            =   150
               TabIndex        =   24
               Top             =   2400
               Width           =   525
            End
            Begin VB.Label LblEndereço 
               AutoSize        =   -1  'True
               Caption         =   "En&dereço :"
               Height          =   210
               Left            =   150
               TabIndex        =   21
               Top             =   2050
               Width           =   780
            End
            Begin VB.Label LblCepDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2250
               TabIndex        =   20
               Top             =   1700
               Width           =   5925
            End
            Begin VB.Label LblCep 
               AutoSize        =   -1  'True
               Caption         =   "Ce&p :"
               Height          =   210
               Left            =   150
               TabIndex        =   18
               Top             =   1700
               Width           =   375
            End
            Begin VB.Label LblRazao 
               AutoSize        =   -1  'True
               Caption         =   "&Razão Social :"
               Height          =   210
               Left            =   150
               TabIndex        =   16
               Top             =   1350
               Width           =   1035
            End
            Begin VB.Label LblNome 
               AutoSize        =   -1  'True
               Caption         =   "&Nome :"
               Height          =   210
               Left            =   150
               TabIndex        =   11
               Top             =   650
               Width           =   495
            End
            Begin VB.Label LblTipoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1620
               TabIndex        =   15
               Top             =   1000
               Width           =   3210
            End
            Begin VB.Label LblTipo 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo :"
               Height          =   210
               Left            =   150
               TabIndex        =   13
               Top             =   1000
               Width           =   390
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "C&ódigo :"
               Height          =   210
               Left            =   150
               TabIndex        =   3
               Top             =   300
               Width           =   585
            End
            Begin VB.Label LblVinculo 
               AutoSize        =   -1  'True
               Caption         =   "&Vínculo :"
               Height          =   210
               Left            =   150
               TabIndex        =   28
               Top             =   2745
               Width           =   630
            End
            Begin VB.Label LblVinculoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2050
               TabIndex        =   30
               Top             =   2750
               Width           =   7110
            End
         End
         Begin Threed.SSCommand CmdOkEfetivar 
            Height          =   540
            Index           =   3
            Left            =   10100
            TabIndex        =   190
            ToolTipText     =   "EFETIVAR"
            Top             =   3900
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "frmcadfornecedor.frx":8104
         End
         Begin Threed.SSCommand CmdOkEfetivar 
            Height          =   540
            Index           =   0
            Left            =   -64900
            TabIndex        =   191
            ToolTipText     =   "EFETIVAR"
            Top             =   3900
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "frmcadfornecedor.frx":89DE
         End
         Begin Threed.SSCommand CmdOkEfetivar 
            Height          =   540
            Index           =   1
            Left            =   -64900
            TabIndex        =   192
            ToolTipText     =   "EFETIVAR"
            Top             =   3900
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "frmcadfornecedor.frx":92B8
         End
         Begin Threed.SSCommand CmdOkEfetivar 
            Height          =   540
            Index           =   2
            Left            =   -64900
            TabIndex        =   193
            ToolTipText     =   "EFETIVAR"
            Top             =   3900
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "frmcadfornecedor.frx":9B92
         End
         Begin Threed.SSCommand CmdOkEfetivar 
            Height          =   540
            Index           =   4
            Left            =   -65000
            TabIndex        =   187
            ToolTipText     =   "EFETIVAR"
            Top             =   400
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "frmcadfornecedor.frx":A46C
         End
         Begin Threed.SSCommand CmdOkEfetivar 
            Height          =   540
            Index           =   5
            Left            =   -64900
            TabIndex        =   194
            ToolTipText     =   "EFETIVAR"
            Top             =   3900
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "frmcadfornecedor.frx":AD46
         End
         Begin Threed.SSCommand CmdOkEfetivar 
            Height          =   540
            Index           =   6
            Left            =   -64900
            TabIndex        =   195
            ToolTipText     =   "EFETIVAR"
            Top             =   3900
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "frmcadfornecedor.frx":B620
         End
         Begin Threed.SSCommand CmdOkEfetivar 
            Height          =   540
            Index           =   7
            Left            =   -64900
            TabIndex        =   198
            ToolTipText     =   "EFETIVAR"
            Top             =   3900
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "frmcadfornecedor.frx":BEFA
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   7
            Left            =   -74800
            TabIndex        =   199
            Top             =   4500
            Width           =   10500
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   6
            Left            =   -74800
            TabIndex        =   197
            Top             =   4500
            Width           =   10500
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   5
            Left            =   -74800
            TabIndex        =   177
            Top             =   4500
            Width           =   10500
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   4
            Left            =   -74900
            TabIndex        =   188
            Top             =   400
            Width           =   10500
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   2
            Left            =   -74800
            TabIndex        =   104
            Top             =   4500
            Width           =   10500
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   1
            Left            =   -74800
            TabIndex        =   70
            Top             =   4500
            Width           =   10500
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   0
            Left            =   -74800
            TabIndex        =   45
            Top             =   4500
            Width           =   10500
         End
         Begin VB.Label LblNavegacao 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Index           =   3
            Left            =   200
            TabIndex        =   31
            Top             =   4500
            Width           =   10500
         End
      End
   End
End
Attribute VB_Name = "FrmCadFornecedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblFornecedorAux As Recordset
Dim TblFornecedor As Recordset
Dim Codigo As String
Dim TabelaCriada As String
'******************* Contato *******************************
Dim ColunaContatoSel As String
Dim WithEvents TblGridCadFornecedorContato As Recordset
Attribute TblGridCadFornecedorContato.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Screen.MousePointer = 0
    TabNavegacao.Tab = 0
'******************* Contato *******************************
    TabelaTmp = "CadFornecedorContatoTmp"
    IndiceTmp = "Codigo,Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
'******************* Contato *******************************
    Set TblGridCadFornecedorContato = New Recordset
'***********************************************************
    TabNavegacao.Tab = 0
'***********************************************************
    If RegistroExiste("CadFornecedorTipo", "Codigo", "00") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('00','NÃO DEFINIDO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "01") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('01','FORNECEDORES')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "02") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('02','TRANSPORTADORAS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "03") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('03','PREST.SERVIÇOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "04") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('04','PREST.SERVIÇOS ME')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "05") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('05','SERVIÇOS PUBLICOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "06") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('06','BANCOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "07") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('07','IMPOSTOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "08") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('08','SALÁRIOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "09") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('09','CONTRIBUIÇÕES')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "10") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('10','SEGUROS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "11") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('11','PRODUTOR RURAL')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "12") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('12','ASSOCIAÇÕES/ENTIDADE')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "13") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('13','CONSUMIDOR')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "14") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('14','ALUGUEL')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "15") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('15','SERVS DE PF SEM VINC')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "16") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('16','PESSOAS FISICAS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "20") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('20','DISTRIBUIDOR/ATACADISTAS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "97") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('97','OUTRAS UF S/REDUÇÃO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "98") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('98','MICRO EMPRESA/EPP')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("CadFornecedorTipo", "Codigo", "99") = False Then SQL = " INSERT INTO CadFornecedorTipo(Codigo,Nome) VALUES ('99','ORG.PUBLICOS EST.')": AbreTabela.SqlSELECT (SQL)


    PosicionarGrid
    Me.Show
    DoEvents
    Ativa_Botao
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Fornecedores"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Fornecedores"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    '****************************************************************************************************************************
    '********************************************* NOVO BOTAO *******************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr("CADFORNECEDOR")
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + MSqlStr("08")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuBotao WHERE Programa= " + MSqlStr("CADFORNECEDOR")
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO CADFORNECEDOR ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + MSqlStr("CADFORNECEDOR")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Dim Botao(20)
        Botao(1) = "Inclusão"
        Botao(2) = "Exclusão"
        Botao(3) = "Alteração"
        Botao(4) = "Verificar"
        Botao(5) = "Consultar"
        Botao(6) = "Grid de Consulta"
        Botao(7) = "Listagens"
        Botao(8) = "Importar Clientes"
        For A = 1 To 8
            SQL = " INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + MSqlStr("CADFORNECEDOR") + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + MSqlStr(Left("XXXXXXXXXX" + Space(20), 20))
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Programa = " + MSqlStr("CADFORNECEDOR")
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Programa = " + MSqlStr("CADFORNECEDOR") + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Mid(TblCons("BotaoAcesso"), 1, 1) <> "X" Then TlbOpcoes.Buttons(1).Visible = False
    If Mid(TblCons("BotaoAcesso"), 2, 1) <> "X" Then TlbOpcoes.Buttons(2).Visible = False
    If Mid(TblCons("BotaoAcesso"), 3, 1) <> "X" Then TlbOpcoes.Buttons(3).Visible = False
    If Mid(TblCons("BotaoAcesso"), 4, 1) <> "X" Then TlbOpcoes.Buttons(4).Visible = False
    If Mid(TblCons("BotaoAcesso"), 5, 1) <> "X" Then TlbOpcoes.Buttons(5).Visible = False
    If Mid(TblCons("BotaoAcesso"), 6, 1) <> "X" Then TlbOpcoes.Buttons(6).Visible = False
    If Mid(TblCons("BotaoAcesso"), 7, 1) <> "X" Then TlbOpcoes.Buttons(7).Visible = False
    If Mid(TblCons("BotaoAcesso"), 8, 1) <> "X" Then TlbOpcoes.Buttons(9).Visible = False
    '****************************************************************************************************************************
    If Not (Left(ServicoOracle, 6) = "LINNER" Or UsuarioOracle = "LINNER") Then TlbOpcoes.Buttons(2).Visible = False
    '****************************************************************************************************************************
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    '****************************************************************************************************************************
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(11).Enabled = True
    '****************************************************************************************************************************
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
    Opcao = ""
    MensStatusBar ""
    Limpa_Campos
    Desativa_Campos
    If Opcao = "C" Then
        Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
    End If
    Set TblCons = Nothing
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
    TlbOpcoes.Buttons(11).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtTipo.Enabled = True
    TxtNome.Enabled = True
    TxtRazao.Enabled = True
    TxtCep.Enabled = True
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtBairro.Enabled = True
    TxtCadastro.Enabled = True
    TxtVinculo.Enabled = True
    TxtFisJur.Enabled = True
    TxtContaContabil.Enabled = True
    TxtIeRg.Enabled = True
    TxtCnpjCpf.Enabled = True
    TxtFone1.Enabled = True
    TxtFone2.Enabled = True
    TxtCelular.Enabled = True
    TxtFax.Enabled = True
    TxtEmail.Enabled = True
    TxtTipoPagamento.Enabled = True
    TxtTipoSimples.Enabled = True
    TxtRepresentante.Enabled = True
    TxtRepCep.Enabled = True
    TxtRepEndereco.Enabled = True
    TxtRepNumero.Enabled = True
    TxtRepBairro.Enabled = True
    TxtRepFone1.Enabled = True
    TxtRepFone2.Enabled = True
    TxtRepCelular.Enabled = True
    TxtRepFax.Enabled = True
    TxtRepEMail.Enabled = True
    TxtObservacao.Enabled = True
    TxtCreditoIcms.Enabled = True
    TxtCreditoIpi.Enabled = True
    TxtCreditoPis.Enabled = True
    TxtCreditoCofins.Enabled = True
    TxtCreditoBasePis.Enabled = True
    TxtCreditoBaseCofins.Enabled = True
    TxtCatEntrPrazo.Enabled = True
    TxtCatConformidade.Enabled = True
    TxtCatPreco.Enabled = True
    TxtCatQualidade.Enabled = True
    TxtCatUnico.Enabled = True
    TxtCatPosVenda.Enabled = True
    TxtCatIso.Enabled = True
    TxtCatAtendimento.Enabled = True
    TxtCatPagamento.Enabled = True
    TxtCatDisponibilidade.Enabled = True
    TxtCatNecessario.Enabled = True
    TxtCatOutro.Enabled = True
    TxtAtivo.Enabled = True
    TxtCrossDock.Enabled = True
    TxtCategoria.Enabled = True
    TxtCondicaoPadrao.Enabled = True
    TxtSenha.Enabled = True
    ChkWeb.Enabled = True
    TxtOpBanco.Enabled = True
    TxtOpAgencia.Enabled = True
    TxtOpConta.Enabled = True
    TxtSpbBanco.Enabled = True
    TxtSpbAgencia.Enabled = True
    TxtSpbConta.Enabled = True
    TxtSpbCnpjCpf.Enabled = True
    TxtSpbNome.Enabled = True
    TxtOpCnpjCpf.Enabled = True
    TxtOpContaId.Enabled = True
    TxtSpbContaId.Enabled = True
    TxtOpContaTipo.Enabled = True
    TxtSpbContaTipo.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtTipo.Enabled = False
    TxtNome.Enabled = False
    TxtRazao.Enabled = False
    TxtCep.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtBairro.Enabled = False
    TxtCadastro.Enabled = False
    TxtVinculo.Enabled = False
    TxtFisJur.Enabled = False
    TxtContaContabil.Enabled = False
    TxtIeRg.Enabled = False
    TxtCnpjCpf.Enabled = False
    TxtFone1.Enabled = False
    TxtFone2.Enabled = False
    TxtCelular.Enabled = False
    TxtFax.Enabled = False
    TxtEmail.Enabled = False
    TxtTipoPagamento.Enabled = False
    TxtTipoPagamento.Enabled = False
    TxtRepresentante.Enabled = False
    TxtRepCep.Enabled = False
    TxtRepEndereco.Enabled = False
    TxtRepNumero.Enabled = False
    TxtRepBairro.Enabled = False
    TxtRepFone1.Enabled = False
    TxtRepFone2.Enabled = False
    TxtRepCelular.Enabled = False
    TxtRepFax.Enabled = False
    TxtRepEMail.Enabled = False
    TxtObservacao.Enabled = False
    TxtCreditoIcms.Enabled = False
    TxtCreditoIpi.Enabled = False
    TxtCreditoPis.Enabled = False
    TxtCreditoCofins.Enabled = False
    TxtCreditoBasePis.Enabled = False
    TxtCreditoBaseCofins.Enabled = False
    TxtCatEntrPrazo.Enabled = False
    TxtCatConformidade.Enabled = False
    TxtCatPreco.Enabled = False
    TxtCatQualidade.Enabled = False
    TxtCatUnico.Enabled = False
    TxtCatPosVenda.Enabled = False
    TxtCatIso.Enabled = False
    TxtCatAtendimento.Enabled = False
    TxtCatPagamento.Enabled = False
    TxtCatDisponibilidade.Enabled = False
    TxtCatNecessario.Enabled = False
    TxtCatOutro.Enabled = False
    TxtAtivo.Enabled = False
    TxtCrossDock.Enabled = False
    TxtCategoria.Enabled = False
    TxtCondicaoPadrao.Enabled = False
    TxtSenha.Enabled = False
    ChkWeb.Enabled = False
    TxtOpBanco.Enabled = False
    TxtOpAgencia.Enabled = False
    TxtOpConta.Enabled = False
    TxtSpbBanco.Enabled = False
    TxtSpbAgencia.Enabled = False
    TxtSpbConta.Enabled = False
    TxtSpbCnpjCpf.Enabled = False
    TxtSpbNome.Enabled = False
    TxtOpCnpjCpf.Enabled = False
    TxtOpContaId.Enabled = False
    TxtSpbContaId.Enabled = False
    TxtOpContaTipo.Enabled = False
    TxtSpbContaTipo.Enabled = False
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
'******************* Contato *******************************
    SQL = " DELETE CadFornecedorContatoTmp"
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = " INSERT INTO CadFornecedorContatoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadFornecedorContato " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    SQL = " SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TblFornecedor("Codigo"))
    Set TblFornecedorAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblFornecedorAux("Codigo"))) Then TxtCodigo = TblFornecedorAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblFornecedorAux("Tipo"))) Then TxtTipo = TblFornecedorAux("Tipo") Else TxtTipo = ""
    If Not (IsNull(TblFornecedorAux("Nome"))) Then TxtNome = TblFornecedorAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblFornecedorAux("Razao"))) Then TxtRazao = TblFornecedorAux("Razao") Else TxtRazao = ""
    If Not (IsNull(TblFornecedorAux("Cep"))) Then TxtCep = TblFornecedorAux("Cep") Else TxtCep = ""
    If Not (IsNull(TblFornecedorAux("Endereco"))) Then TxtEndereco = TblFornecedorAux("Endereco") Else TxtEndereco = ""
    If Not (IsNull(TblFornecedorAux("Numero"))) Then TxtNumero = TblFornecedorAux("Numero") Else TxtNumero = ""
    If Not (IsNull(TblFornecedorAux("Bairro"))) Then TxtBairro = TblFornecedorAux("Bairro") Else TxtBairro = ""
    If Not (IsNull(TblFornecedorAux("Cadastro"))) Then TxtCadastro = TblFornecedorAux("Cadastro") Else TxtCadastro = ""
    If Not (IsNull(TblFornecedorAux("Vinculo"))) Then TxtVinculo = TblFornecedorAux("Vinculo") Else TxtVinculo = ""
    If Not (IsNull(TblFornecedorAux("FisJur"))) Then TxtFisJur = TblFornecedorAux("FisJur") Else TxtFisJur = ""
    If Not (IsNull(TblFornecedorAux("ContaContabil"))) Then TxtContaContabil = TblFornecedorAux("ContaContabil") Else TxtContaContabil = ""
    If Not (IsNull(TblFornecedorAux("IERG"))) Then TxtIeRg = TblFornecedorAux("IERG") Else TxtIeRg = ""
    If Not (IsNull(TblFornecedorAux("CNPJCPF"))) Then TxtCnpjCpf = TblFornecedorAux("CNPJCPF") Else TxtCnpjCpf = ""
    If Not (IsNull(TblFornecedorAux("Fone1"))) Then TxtFone1 = TblFornecedorAux("Fone1") Else TxtFone1 = ""
    If Not (IsNull(TblFornecedorAux("Fone2"))) Then TxtFone2 = TblFornecedorAux("Fone2") Else TxtFone2 = ""
    If Not (IsNull(TblFornecedorAux("Celular"))) Then TxtCelular = TblFornecedorAux("Celular") Else TxtCelular = ""
    If Not (IsNull(TblFornecedorAux("Fax"))) Then TxtFax = TblFornecedorAux("Fax") Else TxtFax = ""
    If Not (IsNull(TblFornecedorAux("TipoPagamento"))) Then TxtTipoPagamento = TblFornecedorAux("TipoPagamento") Else TxtTipoPagamento = ""
    If Not (IsNull(TblFornecedorAux("TipoSimples"))) Then TxtTipoSimples = TblFornecedorAux("TipoSimples") Else TxtTipoSimples = ""
    If Not (IsNull(TblFornecedorAux("EMail"))) Then TxtEmail = TblFornecedorAux("EMail") Else TxtEmail = ""
    If Not (IsNull(TblFornecedorAux("Representante"))) Then TxtRepresentante = TblFornecedorAux("Representante") Else TxtRepresentante = ""
    If Not (IsNull(TblFornecedorAux("RepCep"))) Then TxtRepCep = TblFornecedorAux("RepCep") Else TxtRepCep = ""
    If Not (IsNull(TblFornecedorAux("RepEndereco"))) Then TxtRepEndereco = TblFornecedorAux("RepEndereco") Else TxtRepEndereco = ""
    If Not (IsNull(TblFornecedorAux("RepNumero"))) Then TxtRepNumero = TblFornecedorAux("RepNumero") Else TxtRepNumero = ""
    If Not (IsNull(TblFornecedorAux("RepBairro"))) Then TxtRepBairro = TblFornecedorAux("RepBairro") Else TxtRepBairro = ""
    If Not (IsNull(TblFornecedorAux("RepFone1"))) Then TxtRepFone1 = TblFornecedorAux("RepFone1") Else TxtRepFone1 = ""
    If Not (IsNull(TblFornecedorAux("RepFone2"))) Then TxtRepFone2 = TblFornecedorAux("RepFone2") Else TxtRepFone2 = ""
    If Not (IsNull(TblFornecedorAux("RepCelular"))) Then TxtRepCelular = TblFornecedorAux("RepCelular") Else TxtRepCelular = ""
    If Not (IsNull(TblFornecedorAux("RepFax"))) Then TxtRepFax = TblFornecedorAux("RepFax") Else TxtRepFax = ""
    If Not (IsNull(TblFornecedorAux("RepEMail"))) Then TxtRepEMail = TblFornecedorAux("RepEMail") Else TxtRepEMail = ""
    If Not (IsNull(TblFornecedorAux("Observacao"))) Then TxtObservacao = TblFornecedorAux("Observacao") Else TxtObservacao = ""
    If Not (IsNull(TblFornecedorAux("CreditoIcms"))) Then TxtCreditoIcms = TblFornecedorAux("CreditoIcms") Else TxtCreditoIcms = ""
    If Not (IsNull(TblFornecedorAux("CreditoIpi"))) Then TxtCreditoIpi = TblFornecedorAux("CreditoIpi") Else TxtCreditoIpi = ""
    If Not (IsNull(TblFornecedorAux("CreditoPis"))) Then TxtCreditoPis = TblFornecedorAux("CreditoPis") Else TxtCreditoPis = ""
    If Not (IsNull(TblFornecedorAux("CreditoCofins"))) Then TxtCreditoCofins = TblFornecedorAux("CreditoCofins") Else TxtCreditoCofins = ""
    If Not (IsNull(TblFornecedorAux("CreditoBasePis"))) Then TxtCreditoBasePis = TblFornecedorAux("CreditoBasePis") Else TxtCreditoBasePis = ""
    If Not (IsNull(TblFornecedorAux("CreditoBaseCofins"))) Then TxtCreditoBaseCofins = TblFornecedorAux("CreditoBaseCofins") Else TxtCreditoBaseCofins = ""
    If Not (IsNull(TblFornecedorAux("CatEntrPrazo"))) Then TxtCatEntrPrazo = TblFornecedorAux("CatEntrPrazo") Else TxtCatEntrPrazo = ""
    If Not (IsNull(TblFornecedorAux("CatConformidade"))) Then TxtCatConformidade = TblFornecedorAux("CatConformidade") Else TxtCatConformidade = ""
    If Not (IsNull(TblFornecedorAux("CatPreco"))) Then TxtCatPreco = TblFornecedorAux("CatPreco") Else TxtCatPreco = ""
    If Not (IsNull(TblFornecedorAux("CatQualidade"))) Then TxtCatQualidade = TblFornecedorAux("CatQualidade") Else TxtCatQualidade = ""
    If Not (IsNull(TblFornecedorAux("CatUnico"))) Then TxtCatUnico = TblFornecedorAux("CatUnico") Else TxtCatUnico = ""
    If Not (IsNull(TblFornecedorAux("CatPosVenda"))) Then TxtCatPosVenda = TblFornecedorAux("CatPosVenda") Else TxtCatPosVenda = ""
    If Not (IsNull(TblFornecedorAux("CatIso"))) Then TxtCatIso = TblFornecedorAux("CatIso") Else TxtCatIso = ""
    If Not (IsNull(TblFornecedorAux("CatAtendimento"))) Then TxtCatAtendimento = TblFornecedorAux("CatAtendimento") Else TxtCatAtendimento = ""
    If Not (IsNull(TblFornecedorAux("CatPagamento"))) Then TxtCatPagamento = TblFornecedorAux("CatPagamento") Else TxtCatPagamento = ""
    If Not (IsNull(TblFornecedorAux("CatDisponibilidade"))) Then TxtCatDisponibilidade = TblFornecedorAux("CatDisponibilidade") Else TxtCatDisponibilidade = ""
    If Not (IsNull(TblFornecedorAux("CatNecessario"))) Then TxtCatNecessario = TblFornecedorAux("CatNecessario") Else TxtCatNecessario = ""
    If Not (IsNull(TblFornecedorAux("CatOutro"))) Then TxtCatOutro = TblFornecedorAux("CatOutro") Else TxtCatOutro = ""
    If Not (IsNull(TblFornecedorAux("Categoria"))) Then TxtCategoria = TblFornecedorAux("Categoria") Else TxtCategoria = ""
    If Not (IsNull(TblFornecedorAux("CondicaoPadrao"))) Then TxtCondicaoPadrao = TblFornecedorAux("CondicaoPadrao") Else TxtCondicaoPadrao = ""
    If Not (IsNull(TblFornecedorAux("Ativo"))) Then TxtAtivo = TblFornecedorAux("Ativo") Else TxtAtivo = ""
    If Not (IsNull(TblFornecedorAux("CrossDock"))) Then TxtCrossDock = TblFornecedorAux("CrossDock") Else TxtCrossDock = ""
    If Not (IsNull(TblFornecedorAux("Senha"))) Then TxtSenha = TblFornecedorAux("Senha") Else TxtSenha = ""
    If Not (IsNull(TblFornecedorAux("CotacaoWeb"))) Then ChkWeb.Value = 1 Else ChkWeb.Value = 0
    If Not (IsNull(TblFornecedorAux("OpBanco"))) Then TxtOpBanco = TblFornecedorAux("OpBanco") Else TxtOpBanco = ""
    If Not (IsNull(TblFornecedorAux("OpAgencia"))) Then TxtOpAgencia = TblFornecedorAux("OpAgencia") Else TxtOpAgencia = ""
    If Not (IsNull(TblFornecedorAux("OpConta"))) Then TxtOpConta = TblFornecedorAux("OpConta") Else TxtOpConta = ""
    If Not (IsNull(TblFornecedorAux("SpbBanco"))) Then TxtSpbBanco = TblFornecedorAux("SpbBanco") Else TxtSpbBanco = ""
    If Not (IsNull(TblFornecedorAux("SpbAgencia"))) Then TxtSpbAgencia = TblFornecedorAux("SpbAgencia") Else TxtSpbAgencia = ""
    If Not (IsNull(TblFornecedorAux("SpbConta"))) Then TxtSpbConta = TblFornecedorAux("SpbConta") Else TxtSpbConta = ""
    If Not (IsNull(TblFornecedorAux("SpbCnpjCpf"))) Then TxtSpbCnpjCpf = TblFornecedorAux("SpbCnpjCpf") Else TxtSpbCnpjCpf = ""
    If Not (IsNull(TblFornecedorAux("SpbNome"))) Then TxtSpbNome = TblFornecedorAux("SpbNome") Else TxtSpbNome = ""
    If Not (IsNull(TblFornecedorAux("OpCnpjCpf"))) Then TxtOpCnpjCpf = TblFornecedorAux("OpCnpjCpf") Else TxtOpCnpjCpf = ""
    If Not (IsNull(TblFornecedorAux("OpContaId"))) Then TxtOpContaId = TblFornecedorAux("OpContaId") Else TxtOpContaId = ""
    If Not (IsNull(TblFornecedorAux("SpbContaId"))) Then TxtSpbContaId = TblFornecedorAux("SpbContaId") Else TxtSpbContaId = ""
    If Not (IsNull(TblFornecedorAux("OpContaTipo"))) Then TxtOpContaTipo = TblFornecedorAux("OpContaTipo") Else TxtOpContaTipo = ""
    If Not (IsNull(TblFornecedorAux("SpbContaTipo"))) Then TxtSpbContaTipo = TblFornecedorAux("SpbContaTipo") Else TxtSpbContaTipo = ""
    MascTip = "99#,##": MascCpo = TxtCreditoBasePis: Mascara: TxtCreditoBasePis = MascRet
    MascTip = "99#,##": MascCpo = TxtCreditoBaseCofins: Mascara: TxtCreditoBaseCofins = MascRet
    DescricaoTipo
    DescricaoTipopagamento
    DescricaoVinculo
    DescricaoCep
    DescricaoRepCep
    DescricaoContaContabil
    Codigo = TxtCodigo
    For A = 1 To 6
        LblNavegacao(A) = TxtCodigo + " - " + TxtNome
    Next
    'If TxtFisJur = "J" Then FraJuridica.Visible = False: FraFisica.Visible = True
    'If TxtFisJur = "F" Then FraFisica.Visible = False: FraJuridica.Visible = True
'***********************************************************
'***********************************************************
'***********************************************************
    On Error GoTo 0
'***********************************************************
    TabelaCriada = ""
    CriarTabelaTmp
'***********************************************************
    DisplayContato
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    Tabela = "CadFornecedor"
    If UCase(CaminhoCliente) = UCase("BALAU") Then
        Tabela = "CadFornecedor@Matriz"
    End If
    Dim Mult As Boolean
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    If Opcao = "I" Then TxtAtivo = "X"
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Tipo": CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Razao": CpoTxt(NCpo) = TxtRazao: CpoMas(NCpo) = "A70"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cep": CpoTxt(NCpo) = TxtCep: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Endereco": CpoTxt(NCpo) = TxtEndereco: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Numero": CpoTxt(NCpo) = TxtNumero: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Bairro": CpoTxt(NCpo) = TxtBairro: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cadastro": CpoTxt(NCpo) = TxtCadastro: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fisjur": CpoTxt(NCpo) = TxtFisJur: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Ierg": CpoTxt(NCpo) = TxtIeRg: CpoMas(NCpo) = "A18"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cnpjcpf": CpoTxt(NCpo) = TxtCnpjCpf: CpoMas(NCpo) = "A18"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fone1": CpoTxt(NCpo) = TxtFone1: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fone2": CpoTxt(NCpo) = TxtFone2: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Celular": CpoTxt(NCpo) = TxtCelular: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fax": CpoTxt(NCpo) = TxtFax: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Email": CpoTxt(NCpo) = TxtEmail: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Representante": CpoTxt(NCpo) = TxtRepresentante: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Repcep": CpoTxt(NCpo) = TxtRepCep: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Rependereco": CpoTxt(NCpo) = TxtRepEndereco: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Repnumero": CpoTxt(NCpo) = TxtRepNumero: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Repbairro": CpoTxt(NCpo) = TxtRepBairro: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Repfone1": CpoTxt(NCpo) = TxtRepFone1: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Repfone2": CpoTxt(NCpo) = TxtRepFone2: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Repcelular": CpoTxt(NCpo) = TxtRepCelular: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Repfax": CpoTxt(NCpo) = TxtRepFax: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Repemail": CpoTxt(NCpo) = TxtRepEMail: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Categoria": CpoTxt(NCpo) = TxtCategoria: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CondicaoPadrao": CpoTxt(NCpo) = TxtCondicaoPadrao: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catentrprazo": CpoTxt(NCpo) = TxtCatEntrPrazo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catconformidade": CpoTxt(NCpo) = TxtCatConformidade: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catpreco": CpoTxt(NCpo) = TxtCatPreco: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catqualidade": CpoTxt(NCpo) = TxtCatQualidade: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catunico": CpoTxt(NCpo) = TxtCatUnico: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catposvenda": CpoTxt(NCpo) = TxtCatPosVenda: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catiso": CpoTxt(NCpo) = TxtCatIso: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catatendimento": CpoTxt(NCpo) = TxtCatAtendimento: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catpagamento": CpoTxt(NCpo) = TxtCatPagamento: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catdisponibilidade": CpoTxt(NCpo) = TxtCatDisponibilidade: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catnecessario": CpoTxt(NCpo) = TxtCatNecessario: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Catoutro": CpoTxt(NCpo) = TxtCatOutro: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Senha": CpoTxt(NCpo) = TxtSenha: CpoMas(NCpo) = "A10"
    If ChkWeb.Value = 1 Then
       NCpo = NCpo + 1: CpoTmp(NCpo) = "CotacaoWeb": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
    Else
       NCpo = NCpo + 1: CpoTmp(NCpo) = "CotacaoWeb": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
    End If
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Opbanco": CpoTxt(NCpo) = TxtOpBanco: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Opagencia": CpoTxt(NCpo) = TxtOpAgencia: CpoMas(NCpo) = "A7"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Opconta": CpoTxt(NCpo) = TxtOpConta: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Spbbanco": CpoTxt(NCpo) = TxtSpbBanco: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Spbagencia": CpoTxt(NCpo) = TxtSpbAgencia: CpoMas(NCpo) = "A7"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Spbconta": CpoTxt(NCpo) = TxtSpbConta: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Spbcnpjcpf": CpoTxt(NCpo) = TxtSpbCnpjCpf: CpoMas(NCpo) = "A18"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Spbnome": CpoTxt(NCpo) = TxtSpbNome: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Opcnpjcpf": CpoTxt(NCpo) = TxtOpCnpjCpf: CpoMas(NCpo) = "A18"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Opcontaid": CpoTxt(NCpo) = TxtOpContaId: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Spbcontaid": CpoTxt(NCpo) = TxtSpbContaId: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Opcontatipo": CpoTxt(NCpo) = TxtOpContaTipo: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Spbcontatipo": CpoTxt(NCpo) = TxtSpbContaTipo: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Tipopagamento": CpoTxt(NCpo) = TxtTipoPagamento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TipoSimples": CpoTxt(NCpo) = TxtTipoSimples: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Ativo": CpoTxt(NCpo) = TxtAtivo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CrossDock": CpoTxt(NCpo) = TxtCrossDock: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Vinculo": CpoTxt(NCpo) = TxtVinculo: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Alterado": CpoTxt(NCpo) = CStr(Format(Date, "YYMMDD")) + CStr(Left(Time, 2) + Mid(Time, 4, 2)): CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Contacontabil": CpoTxt(NCpo) = TxtContaContabil: CpoMas(NCpo) = "A5"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Creditoicms": CpoTxt(NCpo) = TxtCreditoIcms: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Creditoipi": CpoTxt(NCpo) = TxtCreditoIpi: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Creditopis": CpoTxt(NCpo) = TxtCreditoPis: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Creditocofins": CpoTxt(NCpo) = TxtCreditoCofins: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoBasePis": CpoTxt(NCpo) = TxtCreditoBasePis: CpoMas(NCpo) = "99#.##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "CreditoBaseCofins": CpoTxt(NCpo) = TxtCreditoBaseCofins: CpoMas(NCpo) = "99#.##"
'******************* Contato *******************************
    SQL = " DELETE CadFornecedorContato WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE " + Tabela + " WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        Mult = False
10
        SQL = " SELECT * FROM " + Tabela + " WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If CaminhoCliente = "BALAU" Then
                Tabela = "CadFornecedor@Matriz"
            Else
                Tabela = "CadFornecedor"
            End If
            TxtCodigo = PSqlCodDisp(Tabela)
            CpoTxt(1) = TxtCodigo
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO " + Tabela + " (" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + CpoTmp(A)
            End If
        Next A
        SQL = SQL + " , " + Chr(13)
        SQL = SQL + " UltimaAlteracao"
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
        SQL = SQL + " , " + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção!!!"
        If Mult = True Then
            '******************* Contato *******************************
             SQL = "UPDATE CadFornecedorContatoTmp SET Codigo = " + MSqlStr(TxtCodigo)
             AbreTabela.SqlSELECT (SQL)
            '***********************************************************
        End If
        '******************* Contato *******************************
        SQL = " INSERT INTO CadFornecedorContato "
        SQL = SQL + " SELECT * FROM CadFornecedorContatoTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '***********************************************************
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE " + Tabela + "  SET " + Chr(13)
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
        SQL = SQL + " , " + Chr(13)
        SQL = SQL + " UltimaAlteracao = "
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        '******************* Contato *******************************
        SQL = " INSERT INTO CadFornecedorContato "
        SQL = SQL + " SELECT * FROM CadFornecedorContatoTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        '***********************************************************
    End If
End Sub
Private Sub Limpa_Campos()
'***********************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    TxtCodigo = ""
    TxtTipo = ""
    TxtNome = ""
    TxtRazao = ""
    TxtCep = ""
    TxtEndereco = ""
    TxtNumero = ""
    TxtBairro = ""
    TxtCadastro = ""
    TxtVinculo = ""
    LblVinculoDescricao.Caption = ""
    TxtFisJur = ""
    TxtContaContabil = ""
    LblContaContabilDescricao.Caption = ""
    TxtIeRg = ""
    TxtCnpjCpf = ""
    TxtFone1 = ""
    TxtFone2 = ""
    TxtCelular = ""
    TxtFax = ""
    TxtEmail = ""
    TxtTipoPagamento = ""
    TxtTipoSimples = ""
    TxtRepresentante = ""
    TxtRepCep = ""
    TxtRepEndereco = ""
    TxtRepNumero = ""
    TxtRepBairro = ""
    TxtRepFone1 = ""
    TxtRepFone2 = ""
    TxtRepCelular = ""
    TxtRepFax = ""
    TxtRepEMail = ""
    TxtObservacao = ""
    TxtCatEntrPrazo = ""
    TxtCatConformidade = ""
    TxtCatPreco = ""
    TxtCatQualidade = ""
    TxtCatUnico = ""
    TxtCatPosVenda = ""
    TxtCatIso = ""
    TxtCatAtendimento = ""
    TxtCatPagamento = ""
    TxtCatDisponibilidade = ""
    TxtCatNecessario = ""
    TxtCatOutro = ""
    TxtAtivo = ""
    TxtCrossDock = ""
    TxtCategoria = ""
    TxtCondicaoPadrao = ""
    TxtSenha = ""
    ChkWeb.Value = 0
    TxtCreditoIcms = ""
    TxtCreditoIpi = ""
    TxtCreditoPis = ""
    TxtCreditoCofins = ""
    TxtCreditoBasePis = ""
    TxtCreditoBaseCofins = ""
    LblTipoDescricao.Caption = ""
    LblTipoPagamentoDescricao.Caption = ""
    LblCepDescricao.Caption = ""
    LblRepCepDescricao.Caption = ""
    TxtOpBanco = ""
    TxtOpAgencia = ""
    TxtOpConta = ""
    TxtSpbBanco = ""
    TxtSpbAgencia = ""
    TxtSpbConta = ""
    TxtSpbCnpjCpf = ""
    TxtSpbNome = ""
    TxtOpCnpjCpf = ""
    TxtOpContaId = ""
    TxtSpbContaId = ""
    TxtOpContaTipo = ""
    TxtSpbContaTipo = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
'******************* Contato *******************************
    ScrollContato = 0
    For A = 0 To 5
        TxtGridContato(A) = ""
    Next A
'***********************************************************
    On Error Resume Next
    SQL = " DELETE CadFornecedorContatoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridCadFornecedorContato.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadFornecedorContato.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridContato.DataSource = TblGridCadFornecedorContato
'***********************************************************
    For A = 0 To 7
        LblNavegacao(A) = ""
    Next A
End Sub
Private Sub PosicionarGrid()
'******************* Contato *******************************
    PosL = 400
    ScrollContato.Min = 0
    ScrollContato.Value = 0
    ScrollContato.Max = 0
    For A = 0 To 5
        TxtGridContato(A).Alignment = DBGridContato.Columns(A).Alignment
        TxtGridContato(A).Top = 0
        TxtGridContato(A).Left = PosL
        TxtGridContato(A).Width = DBGridContato.Columns(A).Width
        ScrollContato.Max = ScrollContato.Max + DBGridContato.Columns(A).Width
        PosL = PosL + DBGridContato.Columns(A).Width
    Next A
'***********************************************************
    FraContatoPrincipal.Caption = ""
    FraContato.Caption = ""
    FraContatoBase.Caption = ""
    FraContatoNavega.Caption = ""
    FraContatoDados.Caption = ""
    FraContatoBase.BorderStyle = 0
    FraContatoNavega.BorderStyle = 0
    FraContatoDados.BorderStyle = 0
    FraContatoBotao.BorderStyle = 0
'***********************************************************
    DBGridContato.Left = 100
    DBGridContato.Top = 50
    DBGridContato.Height = 1420
    DBGridContato.Width = PosL
'***********************************************************
    FraContato.Left = 100
    FraContato.Top = 150
    FraContato.Height = 2800
    FraContato.Width = 10300
'***********************************************************
    FraContatoBase.Left = 700
    FraContatoBase.Top = 120
    FraContatoBase.Height = 2100
    FraContatoBase.Width = PosL + 100
'***********************************************************
    FraContatoNavega.Left = 0
    FraContatoNavega.Top = 0
    FraContatoNavega.Height = 1500
    FraContatoNavega.Width = PosL + 200
'***********************************************************
    FraContatoDados.Left = 0
    FraContatoDados.Top = 1500
    FraContatoDados.Height = 500
    FraContatoDados.Width = PosL + 200
'***********************************************************
    FraContatoBotao.Left = 1000
    FraContatoBotao.Top = 2300
    FraContatoBotao.Height = 400
    FraContatoBotao.Width = 1300
'***********************************************************
    CmdContatoFirst.Left = 100
    CmdContatoFirst.Top = 500
    CmdContatoFirst.Height = 300
    CmdContatoFirst.Width = 300
'***********************************************************
    CmdContatoPrevious.Left = 100
    CmdContatoPrevious.Top = 800
    CmdContatoPrevious.Height = 300
    CmdContatoPrevious.Width = 300
'***********************************************************
    CmdContatoNext.Left = 100
    CmdContatoNext.Top = 1100
    CmdContatoNext.Height = 300
    CmdContatoNext.Width = 300
'***********************************************************
    CmdContatoLast.Left = 100
    CmdContatoLast.Top = 1400
    CmdContatoLast.Height = 300
    CmdContatoLast.Width = 300
'***********************************************************
    CmdContatoScroll.Left = 500
'***********************************************************
End Sub
Private Sub ScrollContato_Change()
'******************* Contato *******************************
    FraContatoNavega.Left = -ScrollContato.Value
    FraContatoDados.Left = -ScrollContato.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TabNavegacao.Tab = 1 Then
        CmdContato_Click (0)
    End If
End Sub
Private Sub Botao_Gravar()
    TabNavegacao.Tab = 0
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtFisJur = "" Then TxtFisJur.SetFocus: Exit Sub
    If TxtCnpjCpf = "" Then TxtCnpjCpf.SetFocus: Exit Sub
    If TxtIeRg = "" Then TxtIeRg.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    If TxtTipo = "" Then TxtTipo.SetFocus: Exit Sub
    If TxtRazao = "" Then TxtRazao.SetFocus: Exit Sub
    If TxtCep = "" Then TxtCep.SetFocus: Exit Sub
    If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
    'If TxtNumero = "" Then TxtNumero.SetFocus: Exit Sub
    'If TxtBairro = "" Then TxtBairro.SetFocus: Exit Sub
    If TxtCadastro = "" Then TxtCadastro.SetFocus: Exit Sub
    If TxtVinculo = "" Then TxtVinculo.SetFocus: Exit Sub
    'TabNavegacao.Tab = 1
    'If TxtFone1 = "" Then TxtFone1.SetFocus: Exit Sub
    'If TxtFone2 = "" Then TxtFone2.SetFocus: Exit Sub
    'If TxtCelular = "" Then TxtCelular.SetFocus: Exit Sub
    'If TxtFax = "" Then TxtFax.SetFocus: Exit Sub
    'If TxtEMail = "" Then TxtEMail.SetFocus: Exit Sub
    'If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    'TabNavegacao.Tab = 2
    'If TxtRepresentante = "" Then  TxtRepresentante.SetFocus: Exit Sub
    'If TxtRepCep = "" ThenTxtRepCep.SetFocus: Exit Sub
    'If TxtRepEndereco = "" ThenTxtRepEndereco.SetFocus: Exit Sub
    'If TxtRepNumero = "" ThenTxtRepNumero.SetFocus: Exit Sub
    'If TxtRepBairro = "" ThenTxtRepBairro.SetFocus: Exit Sub
    'If TxtSenha = "" ThenTxtSenha.SetFocus: Exit Sub
    'If TxtRepFone1 = "" ThenTxtRepFone1.SetFocus: Exit Sub
    'If TxtRepFone2 = "" ThenTxtRepFone2.SetFocus: Exit Sub
    'If TxtRepCelular = "" ThenTxtRepCelular.SetFocus: Exit Sub
    'If TxtRepFax = "" ThenTxtRepFax.SetFocus: Exit Sub
    'If TxtRepEMail = "" ThenTxtRepEMail.SetFocus: Exit Sub
    'If TxtCatEntrPrazo = "" Then TxtCatEntrPrazo.SetFocus: Exit Sub
    'If TxtCatConformidade = "" Then TxtCatConformidade.SetFocus: Exit Sub
    'If TxtCatPreco = "" Then TxtCatPreco.SetFocus: Exit Sub
    'If TxtCatQualidade = "" Then TxtCatQualidade.SetFocus: Exit Sub
    'If TxtCatUnico = "" Then TxtCatUnico.SetFocus: Exit Sub
    'If TxtCatPosVenda = "" Then TxtCatPosVenda.SetFocus: Exit Sub
    'If TxtCatIso = "" Then TxtCatIso.SetFocus: Exit Sub
    'If TxtCatAtendimento = "" Then TxtCatAtendimento.SetFocus: Exit Sub
    'If TxtCatPagamento = "" Then TxtCatPagamento.SetFocus: Exit Sub
    'If TxtCatDisponibilidade = "" Then TxtCatDisponibilidade.SetFocus: Exit Sub
    'If TxtCatNecessario = "" Then TxtCatNecessario.SetFocus: Exit Sub
    'If TxtCatOutro = "" Then TxtCatOutro.SetFocus: Exit Sub
    'If TxtAtivo = "" Then TxtAtivo.SetFocus: Exit Sub
    'If TxtCrossDock = "" Then TxtCrossDock.SetFocus: Exit Sub
    'If TxtCategoria = "" Then TxtCategoria.SetFocus: Exit Sub
    'If TxtCondicaoPadrao = "" = "" Then TxtCondicaoPadrao.SetFocus: Exit Sub
    TabNavegacao.Tab = 4
    'If TxtContaContabil = "" Then TxtContaContabil.SetFocus: Exit Sub
    If TxtTipoPagamento = "" Then TxtTipoPagamento.SetFocus: Exit Sub
    'If TxtTipoSimples = "" Then TxtTipoSimples.SetFocus: Exit Sub
    'If TxtSpbBanco = "" Then  TxtSpbBanco.SetFocus: Exit Sub
    'If TxtSpbConta = "" Then  TxtSpbConta.SetFocus: Exit Sub
    'If TxtSenha = "" Then  TxtSenha.SetFocus: Exit Sub
    'If TxtSpbAgencia = "" Then  TxtSpbAgencia.SetFocus: Exit Sub
    'If TxtSpbNome = "" Then  TxtSpbNome.SetFocus: Exit Sub
    'If TxtSpbCnpjCpf = "" Then  TxtSpbCnpjCpf.SetFocus: Exit Sub
    'If TxtOpCnpjCpf = "" Then  TxtOpCnpjCpf.SetFocus: Exit Sub
    'If TxtOpContaId = "" Then  TxtOpContaId.SetFocus: Exit Sub
    'If TxtSpbContaId = "" Then  TxtSpbContaId.SetFocus: Exit Sub
    'If TxtSpbCnpjCpf = "" Then  TxtSpbCnpjCpf.SetFocus: Exit Sub
    'If TxtOpContaTipo = "" Then  TxtOpContaTipo.SetFocus: Exit Sub
    'If TxtSpbContaTipo = "" Then  TxtSpbContaTipo.SetFocus: Exit Sub
    TabNavegacao.Tab = 0
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub

Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If ServicoOracle <> UCase("Gerencia") Then
        If TblWorkEmp("Empresa") > "50" Then
            Me.Hide
            MsgBox "Selecione a Empresa <= 50 ...", vbExclamation, "Atenção!!!"
            FrmMnuWorkEmp.Show
            Unload Me
            Exit Sub
        End If
    End If
    TabNavegacao.Tab = 0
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
        Screen.MousePointer = vbHourglass
        SQL = " SELECT Count(*) FROM CadFornecedor WHERE Ativo = " + MSqlStr("X")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCons(0)
        SQL = " SELECT * FROM CadFornecedor WHERE Ativo = " + MSqlStr("X") + " ORDER BY Codigo"
        Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
        Navega.Min = 1
        Navega.SelStart = 1
        TblFornecedor.MoveFirst
        Ler_Tabela
        Proximo.SetFocus
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdListar" Then
        FrmCadFornecedorRel.Show
        Unload Me
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadFornecedor.Show
    End If
    If Button.Key = "CmdTipo" Then
        FrmCadFornecedorTipo.Show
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
            TblFornecedor.MoveFirst
            TblFornecedor.Find "Codigo = " + MSqlStr(TxtCodigo)
            If Not (TblFornecedor.EOF) Then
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
Private Sub CmdOkEfetivar_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    Botao_Gravar
End Sub
Private Sub Gravar_Click()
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
    TblFornecedor.MoveFirst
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
    If TblFornecedor.BOF Then Exit Sub
    TblFornecedor.MovePrevious
    If TblFornecedor.BOF Then Exit Sub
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
    If TblFornecedor.EOF Then Exit Sub
    TblFornecedor.MoveNext
    If TblFornecedor.EOF Then Exit Sub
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
    TblFornecedor.MoveLast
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
    Navega.SelStart = TblFornecedor.AbsolutePosition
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
    TblFornecedor.MoveFirst
    TblFornecedor.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    On Error GoTo 1000
    SQL = " SELECT * FROM CadFornecedor WHERE Ativo = " + MSqlStr("X") + " ORDER BY Codigo"
    Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
    TblFornecedor.MoveFirst
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
1000
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNome_Click()
    On Error GoTo 1000
    SQL = " SELECT * FROM CadFornecedor WHERE Ativo = " + MSqlStr("X") + " ORDER BY Razao"
    Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
    TblFornecedor.MoveFirst
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
1000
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
        Screen.MousePointer = vbHourglass
        If CaminhoCliente = "BALAU" Then
            Tabela = "CadFornecedor@Matriz"
        Else
            Tabela = "CadFornecedor"
        End If
        TxtCodigo = PSqlCodDisp(Tabela)
        Screen.MousePointer = 0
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
        FrmGridCadFornecedor.Show
    ElseIf KeyCode = vbKeyF5 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridCodPessoas.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    MensStatusBar ""
    MascTip = "#####-#": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If MVal(Replace(TxtCodigo, "-", "")) = 0 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        If Opcao = "I" Or Opcao = "A" Then
          If TxtCodigo = "00001-9" Or TxtCodigo = "00002-7" Or TxtCodigo = "00003-5" Then
             Ms = "CODIGO 00001-9 EMPRESA MATRIZ" + vbCrLf
             Ms = Ms + "CODIGO 00002-7 ESCRITÓRIO" + vbCrLf
             Ms = Ms + "CODIGO 00003-5 TROCAS CNPJ 50-70"
             MsgBox Ms, vbExclamation, "Atenção !!!"
          End If
        End If
    End If
    SQL = " SELECT Codigo FROM CadFornecedor WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
    If Not (TblFornecedor.EOF) Then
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
        If Opcao = "I" Then
            TxtCreditoIcms = "X"
            TxtCreditoIpi = "X"
            TxtCreditoPis = "X"
            TxtCreditoCofins = "X"
            TxtCreditoBasePis = "100,00"
            TxtCreditoBaseCofins = "100,00"
        End If
    End If
1000
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub TxtTipo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipo = ""
        FocoPoint = True
        Set Foco = Me.TxtTipo
        FrmGridCadFornecedorTipo.Show
    End If
    If KeyCode = vbKeyF5 Then
        TxtTipo = ""
        FocoPoint = True
        Set Foco = Me.TxtTipo
        FrmGridCodPessoas.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipo) <> 0 Then
        MascTip = "##": MascCpo = TxtTipo: Mascara: TxtTipo = MascRet
    End If
    DescricaoTipo
End Sub
Private Sub DescricaoTipo()
    On Error Resume Next
    SQL = " SELECT * FROM CadFornecedorTipo WHERE Codigo = " + MSqlStr(TxtTipo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoDescricao.Caption = ""
        If TxtTipo <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção!!!"
            TxtTipo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
    TxtNome = Trim(TxtNome)
    '-------------------------------------------------------------------
    If TxtRazao = "" Then
        TxtRazao = TxtNome
    End If
    If TxtNome <> "" And (Opcao = "I" Or Opcao = "A") Then
       TxtNome = Dicionario("CadFornecedor", TxtNome, False)
    End If
    '-------------------------------------------------------------------
    If TxtNome <> "" Then
        If Left(TxtNome, 1) >= "0" And Left(TxtNome, 1) <= "9" Then
            TxtNome = Chr(176) + Trim(TxtNome)
        End If
    End If
    For A = 1 To 6
        LblNavegacao(A) = TxtCodigo + " - " + TxtNome
    Next
End Sub
Private Sub TxtRazao_GotFocus()
    If TxtRazao = "" And Opcao = "I" Then TxtRazao = TxtNome
    TxtRazao.SelStart = 0
    TxtRazao.SelLength = Len(TxtRazao)
    TxtRazao.BackColor = &H80000016
End Sub
Private Sub TxtRazao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRazao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRazao_LostFocus()
    TxtRazao.BackColor = &H80000005
    TxtRazao = Trim(TxtRazao)
    If TxtRazao <> "" Then
        If Left(TxtRazao, 1) >= "0" And Left(TxtRazao, 1) <= "9" Then
            TxtRazao = Chr(176) + Trim(TxtRazao)
        End If
    End If
    If TxtRazao <> "" And (Opcao = "I" Or Opcao = "A") Then
       TxtRazao = Dicionario("CadFornecedor", TxtRazao, True)
    End If
End Sub
Private Sub TxtCep_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCep.SelStart = 0
    TxtCep.SelLength = Len(TxtCep)
    TxtCep.BackColor = &H80000016
End Sub
Private Sub TxtCep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCep = ""
        FocoPoint = True
        Set Foco = Me.TxtCep
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCep_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCep_LostFocus()
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        MascTip = "########": MascCpo = TxtCep: Mascara: TxtCep = MascRet
    End If
    DescricaoCep
    TxtCep.BackColor = &H80000005
End Sub
Private Sub DescricaoCep()
    CepPadrao = TxtCep: VerCepPadrao
    SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And Trim(TxtEndereco) = "" Then TxtEndereco = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) And Trim(TxtBairro) = "" Then TxtBairro = TblCons("Bairro")
        IeUf = TblCons("Uf")
        If TxtFisJur = "F" Then Exit Sub
        IeIns = TxtIeRg
        ValidarIE
        If IeInvalido = False Then TxtIeRg.SetFocus
    Else
        LblCepDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCep <> "" Then
                MsgBox "CEP Não Cadastrado", vbExclamation, "Atenção!!!"
                If Opcao = "A" Then TxtCep = ""
                TxtCep.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEndereco_GotFocus()
    TxtEndereco.SelStart = 0
    TxtEndereco.SelLength = Len(TxtEndereco)
    TxtEndereco.BackColor = &H80000016
End Sub
Private Sub TxtEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEndereco_LostFocus()
    TxtEndereco.BackColor = &H80000005
End Sub
Private Sub TxtNumero_GotFocus()
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
    TxtNumero.BackColor = &H80000016
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
End Sub
Private Sub TxtBairro_GotFocus()
    TxtBairro.SelStart = 0
    TxtBairro.SelLength = Len(TxtBairro)
    TxtBairro.BackColor = &H80000016
End Sub
Private Sub TxtBairro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBairro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtCadastro_GotFocus()
    If TxtCadastro = "" And (Opcao = "I" Or Opcao = "A") Then TxtCadastro = Format(Date, "DD/MM/YYYY")
    TxtCadastro.SelStart = 0
    TxtCadastro.SelLength = Len(TxtCadastro)
    TxtCadastro.BackColor = &H80000016
End Sub
Private Sub TxtCadastro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCadastro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCadastro_LostFocus()
    TxtCadastro.BackColor = &H80000005
    If Len(TxtCadastro) <> 0 Then
        Set Foco = Me.TxtCadastro
        MascTip = "##/##/####": MascCpo = TxtCadastro: Mascara: TxtCadastro = MascRet
    End If
End Sub
Private Sub TxtVinculo_GotFocus()
    If TxtVinculo = "" And TxtCodigo <> "" Then
        TxtVinculo = TxtCodigo
    End If
    MensStatusBar "[F1]-Grid"
    TxtVinculo.SelStart = 0
    TxtVinculo.SelLength = Len(TxtVinculo)
    TxtVinculo.BackColor = &H80000016
End Sub
Private Sub TxtVinculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtVinculo = ""
        FocoPoint = True
        Set Foco = Me.TxtVinculo
        FrmGridCadFornecedor.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtVinculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = TabNavegacao.Tab + 1: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtVinculo_LostFocus()
    MensStatusBar ""
    If Len(TxtVinculo) <> 0 Then
        MascTip = "#####": MascCpo = Left(TxtVinculo, 5): Mascara: TxtVinculo = MascRet
        MCalcDacVinculo
        ListaClasseOk = False
    End If
    If TxtVinculo <> TxtCodigo Or Opcao = "A" Then
        DescricaoVinculo
    Else
        LblVinculoDescricao.Caption = TxtNome
    End If
    TxtVinculo.BackColor = &H80000005
End Sub
Private Sub DescricaoVinculo()
    SQL = " SELECT * FROM CadFornecedor WHERE Codigo = " + MSqlStr(TxtVinculo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If IsNull(TblCons("Nome")) Then
            Nome = TblCons("Razao")
        Else
            Nome = TblCons("Nome")
        End If
        LblVinculoDescricao.Caption = Nome
    Else
        LblVinculoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtVinculo <> "" Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção!!!"
                TxtVinculo.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtFisjur_GotFocus()
    TxtFisJur.SelStart = 0
    TxtFisJur.SelLength = Len(TxtFisJur)
    TxtFisJur.BackColor = &H80000016
End Sub
Private Sub TxtFisjur_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFisjur_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFisjur_LostFocus()
    If TxtFisJur <> "" And Not (TxtFisJur = "F" Or TxtFisJur = "J") Then TxtFisJur.SetFocus
    TxtFisJur.BackColor = &H80000005
End Sub
Private Sub TxtContacontabil_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaContabil.SelStart = 0
    TxtContaContabil.SelLength = Len(TxtContaContabil)
    TxtContaContabil.BackColor = &H80000016
End Sub
Private Sub TxtContacontabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaContabil = ""
        FocoPoint = True
        Set Foco = Me.TxtContaContabil
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContacontabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContacontabil_LostFocus()
    TxtContaContabil.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtContaContabil) <> 0 Then
        MascTip = "#####": MascCpo = TxtContaContabil: Mascara: TxtContaContabil = MascRet
    End If
    DescricaoContaContabil
End Sub
Private Sub DescricaoContaContabil()
    If TxtContaContabil = "" Then Exit Sub
    On Error Resume Next
    SQL = " SELECT * FROM ContPlano WHERE LPAD(Redutor,5)  = " + MSqlStr(TxtContaContabil)
    SQL = SQL + " AND   Empresa = " + MSqlStr("01")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaContabilDescricao.Caption = TblCons("Descricao")
    Else
        LblContaContabilDescricao.Caption = ""
        If TxtContaContabil <> "" Then
            MsgBox "Conta Contabil Não Cadastrado para a Empresa " + TblWorkEmp("Empresa"), vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 4
            TxtContaContabil.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtIeRg_GotFocus()
    TxtIeRg.SelStart = 0
    TxtIeRg.SelLength = Len(TxtIeRg)
    TxtIeRg.BackColor = &H80000016
End Sub
Private Sub TxtIeRg_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIeRg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIeRg_LostFocus()
    TxtIeRg.BackColor = &H80000005
    If TxtFisJur = "F" Then Exit Sub
    If (TxtCep <> "" And TxtFisJur = "J") Or Left(TxtIeRg, 1) = "P" Then
        If Left(TxtIeRg, 1) = "P" Then
            IEB$ = ""
            For AIE = 1 To Len(TxtIeRg)
                If Mid(TxtIeRg, AIE, 1) >= "0" And Mid(TxtIeRg, AIE, 1) <= "9" Then
                    IEB$ = IEB$ + Mid(TxtIeRg, AIE, 1)
                End If
            Next AIE
            TxtIeRg = "P-" + Left(IEB$, 8) + "." + Mid(IEB, 9, 1) + "/" + Mid(IEB, 10, 3)
        End If
        SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            IeUf = TblCons("Uf")
            IeIns = TxtIeRg
            ValidarIE
            If IeInvalido = False Then TxtIeRg.SetFocus
        End If
        Set TblCons = Nothing
    Else
        If TxtIeRg = "" Then Exit Sub
        If Left(TxtIeRg, 1) = "P" And TxtFisJur = "J" Then TxtIeRg = "ISENTO"
    End If
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    TxtCnpjCpf.SelStart = 0
    TxtCnpjCpf.SelLength = Len(TxtCnpjCpf)
    TxtCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    If Len(TxtCnpjCpf) > 0 Then
        If Len(RTrim(TxtCnpjCpf)) < 11 Then
            MsgBox "Digite o CNPJ/CPF completo!", vbCritical + vbDefaultButton1 + vbOKOnly, "Atenção!!!"
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
        CgcCpo = ""
        For A = 1 To Len(TxtCnpjCpf)
            If Mid(TxtCnpjCpf, A, 1) >= "0" And Mid(TxtCnpjCpf, A, 1) <= "9" Then
                CgcCpo = CgcCpo + Mid(TxtCnpjCpf, A, 1)
            End If
        Next A
        If TxtFisJur = "F" Then
            CgcCpo = Right("000000000000" + CgcCpo, 11)
            TxtCnpjCpf = Mid(CgcCpo, 1, 3) + "." + Mid(CgcCpo, 4, 3) + "." + Mid(CgcCpo, 7, 3) + "-" + Mid(CgcCpo, 10, 2)
        Else
            CgcCpo = Right("0000000000000000" + CgcCpo, 14)
            TxtCnpjCpf = Mid(CgcCpo, 1, 2) + "." + Mid(CgcCpo, 3, 3) + "." + Mid(CgcCpo, 6, 3) + "/" + Mid(CgcCpo, 9, 4) + "-" + Mid(CgcCpo, 13, 2)
        End If
        GetCgcCpf = TxtCnpjCpf
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
        If Opcao = "I" Then
            SQL = " SELECT * FROM CadFornecedor WHERE CNPJCPF = " + MSqlStr(TxtCnpjCpf)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                MsgBox "CNPJ/CPF JÁ CADASTRADO PARA O FORNECEDOR" + Chr(13) + TblCons("Codigo") + "  " + TblCons("Nome"), vbExclamation, "Atenção!!!"
                Set TblCons = Nothing
            End If
        End If
    End If
    TxtCnpjCpf.BackColor = &H80000005
End Sub
Private Sub TxtFone1_GotFocus()
    TxtFone1.SelStart = 0
    TxtFone1.SelLength = Len(TxtFone1)
    TxtFone1.BackColor = &H80000016
End Sub
Private Sub TxtFone1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFone1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFone1_LostFocus()
    TxtFone1.BackColor = &H80000005
End Sub
Private Sub TxtFone2_GotFocus()
    TxtFone2.SelStart = 0
    TxtFone2.SelLength = Len(TxtFone2)
    TxtFone2.BackColor = &H80000016
End Sub
Private Sub TxtFone2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFone2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFone2_LostFocus()
    TxtFone2.BackColor = &H80000005
End Sub
Private Sub TxtCelular_GotFocus()
    TxtCelular.SelStart = 0
    TxtCelular.SelLength = Len(TxtCelular)
    TxtCelular.BackColor = &H80000016
End Sub
Private Sub TxtCelular_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCelular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtCelular_LostFocus()
    TxtCelular.BackColor = &H80000005
End Sub
Private Sub TxtFax_GotFocus()
    TxtFax.SelStart = 0
    TxtFax.SelLength = Len(TxtFax)
    TxtFax.BackColor = &H80000016
End Sub
Private Sub TxtFax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFax_LostFocus()
    TxtFax.BackColor = &H80000005
End Sub
Private Sub TxtTipopagamento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoPagamento.SelStart = 0
    TxtTipoPagamento.SelLength = Len(TxtTipoPagamento)
    TxtTipoPagamento.BackColor = &H80000016
End Sub
Private Sub TxtTipopagamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoPagamento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoPagamento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipopagamento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtTipopagamento_LostFocus()
    TxtTipoPagamento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoPagamento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoPagamento: Mascara: TxtTipoPagamento = MascRet
    End If
    DescricaoTipopagamento
End Sub
Private Sub DescricaoTipopagamento()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoPagamento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoPagamentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoPagamentoDescricao.Caption = ""
        If TxtTipoPagamento <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipoPagamento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoSimples_GotFocus()
    TxtTipoSimples.SelStart = 0
    TxtTipoSimples.SelLength = Len(TxtTipoSimples)
    TxtTipoSimples.BackColor = &H80000016
End Sub
Private Sub TxtTipoSimples_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoSimples_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdOkEfetivar(5).SetFocus: Exit Sub
    If Not (KeyAscii = Asc("N") Or KeyAscii = Asc("E") Or KeyAscii = Asc("A")) Then KeyAscii = 0
End Sub
Private Sub TxtTipoSimples_LostFocus()
    TxtTipoSimples.BackColor = &H80000005
    If TxtTipoSimples <> "" Then
        TxtCreditoIcms = ""
    End If
End Sub
Private Sub TxtEmail_GotFocus()
    TxtEmail.SelStart = 0
    TxtEmail.SelLength = Len(TxtEmail)
    TxtEmail.BackColor = &H80000016
End Sub
Private Sub TxtEmail_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmail_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(LCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEmail_LostFocus()
    TxtEmail.BackColor = &H80000005
    If Trim(TxtEmail) <> "" Then
        If InStr(TxtEmail, "@") > 0 Then If InStr(TxtEmail, ".") > 0 Then Exit Sub
        MsgBox "E-Mail Inválido", vbExclamation, "Atenção !!!"
        TxtEmail.SetFocus
    End If
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = TabNavegacao.Tab + 1: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtRepresentante_GotFocus()
    TxtRepresentante.SelStart = 0
    TxtRepresentante.SelLength = Len(TxtRepresentante)
    TxtRepresentante.BackColor = &H80000016
End Sub
Private Sub TxtRepresentante_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRepresentante_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRepresentante_LostFocus()
    TxtRepresentante.BackColor = &H80000005
    If Trim(TxtRepresentante) = "" Then
        LblRepCepDescricao.Caption = ""
        TxtRepCep = ""
        TxtRepEndereco = ""
        TxtRepNumero = ""
        TxtRepBairro = ""
    End If
End Sub
Private Sub TxtRepCep_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtRepCep.SelStart = 0
    TxtRepCep.SelLength = Len(TxtRepCep)
    TxtRepCep.BackColor = &H80000016
End Sub
Private Sub TxtRepCep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRepCep = ""
        FocoPoint = True
        Set Foco = Me.TxtRepCep
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRepCep_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRepCep_LostFocus()
    TxtRepCep.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtRepCep) <> 0 Then
        MascTip = "########": MascCpo = TxtRepCep: Mascara: TxtRepCep = MascRet
        DescricaoRepCep
    Else
        LblRepCepDescricao.Caption = ""
        TxtRepCep = ""
        TxtRepEndereco = ""
        TxtRepNumero = ""
        TxtRepBairro = ""
    End If
End Sub
Private Sub DescricaoRepCep()
    If Trim(TxtRepresentante) = "" Then
        LblRepCepDescricao.Caption = ""
        TxtRepCep = ""
        TxtRepEndereco = ""
        TxtRepNumero = ""
        TxtRepBairro = ""
        Exit Sub
    End If
    CepPadrao = TxtRepCep: VerCepPadrao
    On Error Resume Next
    SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtRepCep)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblRepCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And Trim(TxtRepEndereco) = "" Then TxtRepEndereco = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) And Trim(TxtRepBairro) = "" Then TxtRepBairro = TblCons("Bairro")
    Else
        LblRepCepDescricao.Caption = ""
        TxtRepEndereco = ""
        TxtRepNumero = ""
        TxtRepBairro = ""
        If Opcao <> "C" Then
            If TxtCep <> "" Then
                MsgBox "CEP Representante Não Cadastrado", vbExclamation, "Atenção!!!"
                If Opcao = "A" Then TxtRepCep = ""
                TxtRepCep.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtRepEndereco_GotFocus()
    TxtRepEndereco.SelStart = 0
    TxtRepEndereco.SelLength = Len(TxtRepEndereco)
    TxtRepEndereco.BackColor = &H80000016
End Sub
Private Sub TxtRepEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRepEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRepEndereco_LostFocus()
    TxtRepEndereco.BackColor = &H80000005
End Sub
Private Sub TxtRepNumero_GotFocus()
    TxtRepNumero.SelStart = 0
    TxtRepNumero.SelLength = Len(TxtRepNumero)
    TxtRepNumero.BackColor = &H80000016
End Sub
Private Sub TxtRepNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRepNumero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRepNumero_LostFocus()
    TxtRepNumero.BackColor = &H80000005
End Sub
Private Sub TxtRepBairro_GotFocus()
    TxtRepBairro.SelStart = 0
    TxtRepBairro.SelLength = Len(TxtRepBairro)
    TxtRepBairro.BackColor = &H80000016
End Sub
Private Sub TxtRepBairro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRepBairro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRepBairro_LostFocus()
    TxtRepBairro.BackColor = &H80000005
End Sub
Private Sub TxtRepFone1_GotFocus()
    TxtRepFone1.SelStart = 0
    TxtRepFone1.SelLength = Len(TxtRepFone1)
    TxtRepFone1.BackColor = &H80000016
End Sub
Private Sub TxtRepFone1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRepFone1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRepFone1_LostFocus()
    TxtRepFone1.BackColor = &H80000005
End Sub
Private Sub TxtRepFone2_GotFocus()
    TxtRepFone2.SelStart = 0
    TxtRepFone2.SelLength = Len(TxtRepFone2)
    TxtRepFone2.BackColor = &H80000016
End Sub
Private Sub TxtRepFone2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRepFone2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRepFone2_LostFocus()
    TxtRepFone2.BackColor = &H80000005
End Sub
Private Sub TxtRepCelular_GotFocus()
    TxtRepCelular.SelStart = 0
    TxtRepCelular.SelLength = Len(TxtRepCelular)
    TxtRepCelular.BackColor = &H80000016
End Sub
Private Sub TxtRepCelular_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRepCelular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRepCelular_LostFocus()
    TxtRepCelular.BackColor = &H80000005
End Sub
Private Sub TxtRepFax_GotFocus()
    TxtRepFax.SelStart = 0
    TxtRepFax.SelLength = Len(TxtRepFax)
    TxtRepFax.BackColor = &H80000016
End Sub
Private Sub TxtRepFax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRepFax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRepFax_LostFocus()
    TxtRepFax.BackColor = &H80000005
End Sub
Private Sub TxtRepEMail_GotFocus()
    TxtRepEMail.SelStart = 0
    TxtRepEMail.SelLength = Len(TxtRepEMail)
    TxtRepEMail.BackColor = &H80000016
End Sub
Private Sub TxtRepEMail_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtRepEMail_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(LCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = TabNavegacao.Tab + 1: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRepEMail_LostFocus()
    TxtRepEMail.BackColor = &H80000005
    If Trim(TxtRepEMail) <> "" Then
        If InStr(TxtRepEMail, "@") > 0 Then If InStr(TxtRepEMail, ".") > 0 Then Exit Sub
        MsgBox "E-Mail Inválido", vbExclamation, "Atenção !!!"
        TxtRepEMail.SetFocus
    End If
End Sub
Private Sub TxtCatEntrPrazo_GotFocus()
    TxtCatEntrPrazo.SelStart = 0
    TxtCatEntrPrazo.SelLength = Len(TxtCatEntrPrazo)
    TxtCatEntrPrazo.BackColor = &H80000016
End Sub
Private Sub TxtCatEntrPrazo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatEntrPrazo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatEntrPrazo_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCreditoIcms_GotFocus()
    TxtCreditoIcms.SelStart = 0
    TxtCreditoIcms.SelLength = Len(TxtCreditoIcms)
    TxtCreditoIcms.BackColor = &H80000016
End Sub
Private Sub TxtCreditoIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCreditoIcms_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCreditoIcms_LostFocus()
    TxtCreditoIcms.BackColor = &H80000005
End Sub
Private Sub TxtCreditoIcms_DblClick()
    If Trim(TxtCreditoIcms) = "" Then TxtCreditoIcms = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCreditoIcms = "X" Then TxtCreditoIcms = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCreditoIpi_GotFocus()
    TxtCreditoIpi.SelStart = 0
    TxtCreditoIpi.SelLength = Len(TxtCreditoIpi)
    TxtCreditoIpi.BackColor = &H80000016
End Sub
Private Sub TxtCreditoIpi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoIpi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCreditoIpi_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCreditoIpi_LostFocus()
    TxtCreditoIpi.BackColor = &H80000005
End Sub
Private Sub TxtCreditoIpi_DblClick()
    If Trim(TxtCreditoIpi) = "" Then TxtCreditoIpi = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCreditoIpi = "X" Then TxtCreditoIpi = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCreditoPis_GotFocus()
    TxtCreditoPis.SelStart = 0
    TxtCreditoPis.SelLength = Len(TxtCreditoPis)
    TxtCreditoPis.BackColor = &H80000016
End Sub
Private Sub TxtCreditoPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCreditoPis_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCreditoPis_LostFocus()
    TxtCreditoPis.BackColor = &H80000005
    If TxtCreditoPis = "" And TxtCreditoCofins = "" Then TxtCreditoBasePis = "0,00"
End Sub
Private Sub TxtCreditoPis_DblClick()
    If Trim(TxtCreditoPis) = "" Then TxtCreditoPis = "X": TxtCreditoBasePis = "100,00": Sendkeys "{TAB}": Exit Sub
    If TxtCreditoPis = "X" Then TxtCreditoPis = "": TxtCreditoBasePis = "0,00": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCreditoCofins_GotFocus()
    TxtCreditoCofins.SelStart = 0
    TxtCreditoCofins.SelLength = Len(TxtCreditoCofins)
    TxtCreditoCofins.BackColor = &H80000016
End Sub
Private Sub TxtCreditoCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCreditoCofins_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCreditoCofins_LostFocus()
    TxtCreditoCofins.BackColor = &H80000005
    If TxtCreditoPis = "" And TxtCreditoCofins = "" Then TxtCreditoBaseCofins = "0,00"
End Sub
Private Sub TxtCreditoCofins_DblClick()
    If Trim(TxtCreditoCofins) = "" Then TxtCreditoCofins = "X": TxtCreditoBaseCofins = "100,00": Sendkeys "{TAB}": Exit Sub
    If TxtCreditoCofins = "X" Then TxtCreditoCofins = "": TxtCreditoBaseCofins = "0,00": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCreditoBasePis_GotFocus()
    If TxtCreditoPis = "" And TxtCreditoCofins = "" Then TxtCreditoBasePis = "0,00"
    TxtCreditoBasePis.SelStart = 0
    TxtCreditoBasePis.SelLength = Len(TxtCreditoBasePis)
    TxtCreditoBasePis.BackColor = &H80000016
End Sub
Private Sub TxtCreditoBasePis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCreditoBasePis = ""
        FocoPoint = True
        Set Foco = Me.TxtCreditoBasePis
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoBasePis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCreditoBasePis_LostFocus()
    TxtCreditoBasePis.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCreditoBasePis) <> 0 Then
        MascTip = "99#,##": MascCpo = TxtCreditoBasePis: Mascara: TxtCreditoBasePis = MascRet
    End If
    If TxtCreditoPis = "" And TxtCreditoCofins = "" Then TxtCreditoBasePis = "0,00"
End Sub
Private Sub TxtCreditoBaseCofins_GotFocus()
    If TxtCreditoPis = "" And TxtCreditoCofins = "" Then TxtCreditoBaseCofins = "0,00"
    TxtCreditoBaseCofins.SelStart = 0
    TxtCreditoBaseCofins.SelLength = Len(TxtCreditoBaseCofins)
    TxtCreditoBaseCofins.BackColor = &H80000016
End Sub
Private Sub TxtCreditoBaseCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCreditoBaseCofins = ""
        FocoPoint = True
        Set Foco = Me.TxtCreditoBaseCofins
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoBaseCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCreditoBaseCofins_LostFocus()
    TxtCreditoBaseCofins.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCreditoBaseCofins) <> 0 Then
        MascTip = "99#,##": MascCpo = TxtCreditoBaseCofins: Mascara: TxtCreditoBaseCofins = MascRet
    End If
    If TxtCreditoPis = "" And TxtCreditoCofins = "" Then TxtCreditoBaseCofins = "0,00"
End Sub
Private Sub TxtCatEntrPrazo_LostFocus()
    TxtCatEntrPrazo.BackColor = &H80000005
End Sub
Private Sub TxtCatEntrPrazo_DblClick()
    If Trim(TxtCatEntrPrazo) = "" Then TxtCatEntrPrazo = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatEntrPrazo = "X" Then TxtCatEntrPrazo = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatConformidade_GotFocus()
    TxtCatConformidade.SelStart = 0
    TxtCatConformidade.SelLength = Len(TxtCatConformidade)
    TxtCatConformidade.BackColor = &H80000016
End Sub
Private Sub TxtCatConformidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatConformidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatConformidade_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatConformidade_LostFocus()
    TxtCatConformidade.BackColor = &H80000005
End Sub
Private Sub TxtCatConformidade_DblClick()
    If Trim(TxtCatConformidade) = "" Then TxtCatConformidade = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatConformidade = "X" Then TxtCatConformidade = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatPreco_GotFocus()
    TxtCatPreco.SelStart = 0
    TxtCatPreco.SelLength = Len(TxtCatPreco)
    TxtCatPreco.BackColor = &H80000016
End Sub
Private Sub TxtCatPreco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatPreco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatPreco_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatPreco_LostFocus()
    TxtCatPreco.BackColor = &H80000005
End Sub
Private Sub TxtCatPreco_DblClick()
    If Trim(TxtCatPreco) = "" Then TxtCatPreco = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatPreco = "X" Then TxtCatPreco = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatQualidade_GotFocus()
    TxtCatQualidade.SelStart = 0
    TxtCatQualidade.SelLength = Len(TxtCatQualidade)
    TxtCatQualidade.BackColor = &H80000016
End Sub
Private Sub TxtCatQualidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatQualidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatQualidade_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatQualidade_LostFocus()
    TxtCatQualidade.BackColor = &H80000005
End Sub
Private Sub TxtCatQualidade_DblClick()
    If Trim(TxtCatQualidade) = "" Then TxtCatQualidade = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatQualidade = "X" Then TxtCatQualidade = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatUnico_GotFocus()
    TxtCatUnico.SelStart = 0
    TxtCatUnico.SelLength = Len(TxtCatUnico)
    TxtCatUnico.BackColor = &H80000016
End Sub
Private Sub TxtCatUnico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatUnico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatUnico_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatUnico_LostFocus()
    TxtCatUnico.BackColor = &H80000005
End Sub
Private Sub TxtCatUnico_DblClick()
    If Trim(TxtCatUnico) = "" Then TxtCatUnico = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatUnico = "X" Then TxtCatUnico = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatPosVenda_GotFocus()
    TxtCatPosVenda.SelStart = 0
    TxtCatPosVenda.SelLength = Len(TxtCatPosVenda)
    TxtCatPosVenda.BackColor = &H80000016
End Sub
Private Sub TxtCatPosVenda_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatPosVenda_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatPosVenda_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatPosVenda_LostFocus()
    TxtCatPosVenda.BackColor = &H80000005
End Sub
Private Sub TxtCatPosVenda_DblClick()
    If Trim(TxtCatPosVenda) = "" Then TxtCatPosVenda = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatPosVenda = "X" Then TxtCatPosVenda = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatIso_GotFocus()
    TxtCatIso.SelStart = 0
    TxtCatIso.SelLength = Len(TxtCatIso)
    TxtCatIso.BackColor = &H80000016
End Sub
Private Sub TxtCatIso_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatIso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatIso_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatIso_LostFocus()
    TxtCatIso.BackColor = &H80000005
End Sub
Private Sub TxtCatIso_DblClick()
    If Trim(TxtCatIso) = "" Then TxtCatIso = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatIso = "X" Then TxtCatIso = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatAtendimento_GotFocus()
    TxtCatAtendimento.SelStart = 0
    TxtCatAtendimento.SelLength = Len(TxtCatAtendimento)
    TxtCatAtendimento.BackColor = &H80000016
End Sub
Private Sub TxtCatAtendimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatAtendimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatAtendimento_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatAtendimento_LostFocus()
    TxtCatAtendimento.BackColor = &H80000005
End Sub
Private Sub TxtCatAtendimento_DblClick()
    If Trim(TxtCatAtendimento) = "" Then TxtCatAtendimento = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatAtendimento = "X" Then TxtCatAtendimento = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatPagamento_GotFocus()
    TxtCatPagamento.SelStart = 0
    TxtCatPagamento.SelLength = Len(TxtCatPagamento)
    TxtCatPagamento.BackColor = &H80000016
End Sub
Private Sub TxtCatPagamento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatPagamento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatPagamento_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatPagamento_LostFocus()
    TxtCatPagamento.BackColor = &H80000005
End Sub
Private Sub TxtCatPagamento_DblClick()
    If Trim(TxtCatPagamento) = "" Then TxtCatPagamento = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatPagamento = "X" Then TxtCatPagamento = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatDisponibilidade_GotFocus()
    TxtCatDisponibilidade.SelStart = 0
    TxtCatDisponibilidade.SelLength = Len(TxtCatDisponibilidade)
    TxtCatDisponibilidade.BackColor = &H80000016
End Sub
Private Sub TxtCatDisponibilidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatDisponibilidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatDisponibilidade_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatDisponibilidade_LostFocus()
    TxtCatDisponibilidade.BackColor = &H80000005
End Sub
Private Sub TxtCatDisponibilidade_DblClick()
    If Trim(TxtCatDisponibilidade) = "" Then TxtCatDisponibilidade = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatDisponibilidade = "X" Then TxtCatDisponibilidade = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatNecessario_GotFocus()
    TxtCatNecessario.SelStart = 0
    TxtCatNecessario.SelLength = Len(TxtCatNecessario)
    TxtCatNecessario.BackColor = &H80000016
End Sub
Private Sub TxtCatNecessario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatNecessario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatNecessario_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatNecessario_LostFocus()
    TxtCatNecessario.BackColor = &H80000005
End Sub
Private Sub TxtCatNecessario_DblClick()
    If Trim(TxtCatNecessario) = "" Then TxtCatNecessario = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatNecessario = "X" Then TxtCatNecessario = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCatOutro_GotFocus()
    TxtCatOutro.SelStart = 0
    TxtCatOutro.SelLength = Len(TxtCatOutro)
    TxtCatOutro.BackColor = &H80000016
End Sub
Private Sub TxtCatOutro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCatOutro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCatOutro_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCatOutro_LostFocus()
    TxtCatOutro.BackColor = &H80000005
End Sub
Private Sub TxtCatOutro_DblClick()
    If Trim(TxtCatOutro) = "" Then TxtCatOutro = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCatOutro = "X" Then TxtCatOutro = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCategoria_GotFocus()
    If Opcao = "I" Or Opcao = "A" Then
        Cat = 0
        If TxtCatEntrPrazo <> "" Then Cat = Cat + 1
        If TxtCatConformidade <> "" Then Cat = Cat + 1
        If TxtCatPreco <> "" Then Cat = Cat + 1
        If TxtCatQualidade <> "" Then Cat = Cat + 1
        If TxtCatUnico <> "" Then Cat = Cat + 1
        If TxtCatPosVenda <> "" Then Cat = Cat + 1
        If TxtCatIso <> "" Then Cat = Cat + 1
        If TxtCatAtendimento <> "" Then Cat = Cat + 1
        If TxtCatPagamento <> "" Then Cat = Cat + 1
        If TxtCatDisponibilidade <> "" Then Cat = Cat + 1
        If TxtCatNecessario <> "" Then Cat = Cat + 1
        If TxtCatOutro <> "" Then Cat = Cat + 1
        If TxtCategoria <> "" Then Cat = Cat + 1
        TxtCategoria = "D"
        If Cat > 4 Then TxtCategoria = "C"
        If Cat > 6 Then TxtCategoria = "B"
        If Cat > 8 Then TxtCategoria = "A"
    End If
    TxtCategoria.SelStart = 0
    TxtCategoria.SelLength = Len(TxtCategoria)
    TxtCategoria.BackColor = &H80000016
End Sub
Private Sub TxtCategoria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCategoria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCategoria_LostFocus()
    TxtCategoria.BackColor = &H80000005
End Sub
Private Sub TxtAtivo_DblClick()
    If Trim(TxtAtivo) = "" Then TxtAtivo = "X": Sendkeys "{TAB}": Exit Sub
    If TxtAtivo = "X" Then TxtAtivo = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtAtivo_GotFocus()
    TxtAtivo.SelStart = 0
    TxtAtivo.SelLength = Len(TxtAtivo)
    TxtAtivo.BackColor = &H80000016
End Sub
Private Sub TxtAtivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAtivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtAtivo_DblClick: KeyAscii = 0
End Sub
Private Sub TxtAtivo_LostFocus()
    TxtAtivo.BackColor = &H80000005
End Sub
Private Sub TxtCrossDock_DblClick()
    If Trim(TxtCrossDock) = "" Then TxtCrossDock = "X": Sendkeys "{TAB}": Exit Sub
    If TxtCrossDock = "X" Then TxtCrossDock = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCrossDock_GotFocus()
    TxtCrossDock.SelStart = 0
    TxtCrossDock.SelLength = Len(TxtCrossDock)
    TxtCrossDock.BackColor = &H80000016
End Sub
Private Sub TxtCrossDock_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrossDock_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCrossDock_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCrossDock_LostFocus()
    TxtCrossDock.BackColor = &H80000005
End Sub
Private Sub TxtCondicaoPadrao_GotFocus()
    TxtCondicaoPadrao.SelStart = 0
    TxtCondicaoPadrao.SelLength = Len(TxtCondicaoPadrao)
    TxtCondicaoPadrao.BackColor = &H80000016
End Sub
Private Sub TxtCondicaoPadrao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtCondicaoPadrao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = TabNavegacao.Tab + 1: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtCondicaoPadrao_LostFocus()
    TxtCondicaoPadrao.BackColor = &H80000005
End Sub
Private Sub TxtSenha_GotFocus()
    If Opcao = "I" Or Opcao = "A" Then
        If TxtSenha = "" Then TxtSenha = Mid(TxtCodigo, 2, 4)
    End If
    TxtSenha.SelStart = 0
    TxtSenha.SelLength = Len(TxtSenha)
    TxtSenha.BackColor = &H80000016
End Sub
Private Sub TxtSenha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSenha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtSenha_LostFocus()
    TxtSenha.BackColor = &H80000005
End Sub
Private Sub TxtOpBanco_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtOpBanco.SelStart = 0
    TxtOpBanco.SelLength = Len(TxtOpBanco)
    TxtOpBanco.BackColor = &H80000016
End Sub
Private Sub TxtOpBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        'TxtOpBanco = ""
        FocoPoint = True
        Set Foco = Me.TxtOpBanco
        FrmGridCobBanco.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOpBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtOpBanco_LostFocus()
    TxtOpBanco.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtOpBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtOpBanco: Mascara: TxtOpBanco = MascRet
        DescricaoOpBanco
    End If
    If MVal(TxtOpBanco) = 0 Then
        TxtOpBanco = ""
        TxtOpAgencia = ""
        TxtOpConta = ""
    End If
End Sub
Private Sub DescricaoOpBanco()
    On Error Resume Next
    SQL = " SELECT * FROM CobBanco WHERE Codigo = " + MSqlStr(TxtOpBanco)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Banco Febraban OP  Não Cadastrado", vbExclamation, "Atenção !!!"
        Set TblCons = Nothing
        TxtOpBanco.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtOpAgencia_GotFocus()
    TxtOpAgencia.SelStart = 0
    TxtOpAgencia.SelLength = Len(TxtOpAgencia)
    TxtOpAgencia.BackColor = &H80000016
End Sub
Private Sub TxtOpAgencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOpAgencia_LostFocus()
    TxtOpAgencia.BackColor = &H80000005
End Sub
Private Sub TxtOpAgencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtOpConta_GotFocus()
    TxtOpConta.SelStart = 0
    TxtOpConta.SelLength = Len(TxtOpConta)
    TxtOpConta.BackColor = &H80000016
End Sub
Private Sub TxtOpConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOpConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtOpConta_LostFocus()
    TxtOpConta.BackColor = &H80000005
End Sub
Private Sub TxtOpCnpjCpf_GotFocus()
    TxtOpCnpjCpf.SelStart = 0
    TxtOpCnpjCpf.SelLength = Len(TxtOpCnpjCpf)
    TxtOpCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtOpCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOpCnpjCpf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtOpCnpjCpf_LostFocus()
    If Len(TxtOpCnpjCpf) > 0 Then
        If Len(RTrim(TxtOpCnpjCpf)) < 11 Then
            MsgBox "Digite o CNPJ/CPF completo!", vbCritical + vbDefaultButton1 + vbOKOnly, "Atenção !!!"
            TxtOpCnpjCpf.SetFocus
            Exit Sub
        End If
        CgcCpo = ""
        For A = 1 To Len(TxtOpCnpjCpf)
            If Mid(TxtOpCnpjCpf, A, 1) >= "0" And Mid(TxtOpCnpjCpf, A, 1) <= "9" Then
                CgcCpo = CgcCpo + Mid(TxtOpCnpjCpf, A, 1)
            End If
        Next A
        CgcCpo = Right("0000000000000000" + CgcCpo, 14)
        TxtOpCnpjCpf = Mid(CgcCpo, 1, 2) + "." + Mid(CgcCpo, 3, 3) + "." + Mid(CgcCpo, 6, 3) + "/" + Mid(CgcCpo, 9, 4) + "-" + Mid(CgcCpo, 13, 2)
        GetCgcCpf = TxtOpCnpjCpf
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtOpCnpjCpf.SetFocus
            Exit Sub
        End If
        If Opcao = "I" Then
            SQL = " SELECT * FROM CadFornecedor WHERE CNPJCPF = " + MSqlStr(TxtOpCnpjCpf)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                MsgBox "CNPJ/CPF JÁ CADASTRADO PARA O FORNECEDOR" + Chr(13) + TblCons("Codigo") + "  " + TblCons("Nome"), vbExclamation, "Atenção !!!"
                Set TblCons = Nothing
            End If
        End If
    End If
    TxtOpCnpjCpf.BackColor = &H80000005
End Sub
Private Sub TxtOpContaTipo_GotFocus()
    TxtOpContaTipo.SelStart = 0
    TxtOpContaTipo.SelLength = Len(TxtOpContaTipo)
    TxtOpContaTipo.BackColor = &H80000016
End Sub
Private Sub TxtOpContaTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOpContaTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtOpContaTipo_LostFocus()
    TxtOpContaTipo.BackColor = &H80000005
End Sub
Private Sub TxtOpContaId_GotFocus()
    TxtOpContaId.SelStart = 0
    TxtOpContaId.SelLength = Len(TxtOpContaId)
    TxtOpContaId.BackColor = &H80000016
End Sub
Private Sub TxtOpContaId_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOpContaId_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtOpContaId_LostFocus()
    TxtOpContaId.BackColor = &H80000005
End Sub
Private Sub TxtSpbBanco_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtSpbBanco.SelStart = 0
    TxtSpbBanco.SelLength = Len(TxtSpbBanco)
    TxtSpbBanco.BackColor = &H80000016
End Sub
Private Sub TxtSpbBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        'TxtSpbBanco = ""
        FocoPoint = True
        Set Foco = Me.TxtSpbBanco
        FrmGridCobBanco.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSpbBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtSpbBanco_LostFocus()
    TxtSpbBanco.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtSpbBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtSpbBanco: Mascara: TxtSpbBanco = MascRet
        DescricaoSpbBanco
    End If
    If MVal(TxtSpbBanco) = 0 Then
        TxtSpbBanco = ""
        TxtSpbAgencia = ""
        TxtSpbConta = ""
        TxtSpbNome = ""
        TxtSpbCnpjCpf = ""
    Else
        If TxtSpbNome = "" Then TxtSpbNome = TxtRazao
        If TxtFisJur = "F" Then
            If TxtSpbCnpjCpf = "" Then TxtSpbCnpjCpf = TxtCnpjCpf
        End If
    End If
End Sub
Private Sub DescricaoSpbBanco()
    On Error Resume Next
    SQL = " SELECT * FROM CobBanco WHERE Codigo = " + MSqlStr(TxtSpbBanco)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Banco Febraban SPB  Não Cadastrado", vbExclamation, "Atenção !!!"
        Set TblCons = Nothing
        TxtSpbBanco.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtSpbAgencia_GotFocus()
    TxtSpbAgencia.SelStart = 0
    TxtSpbAgencia.SelLength = Len(TxtSpbAgencia)
    TxtSpbAgencia.BackColor = &H80000016
End Sub
Private Sub TxtSpbAgencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSpbAgencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtSpbAgencia_LostFocus()
    TxtSpbAgencia.BackColor = &H80000005
End Sub
Private Sub TxtSpbConta_GotFocus()
    TxtSpbConta.SelStart = 0
    TxtSpbConta.SelLength = Len(TxtSpbConta)
    TxtSpbConta.BackColor = &H80000016
End Sub
Private Sub TxtSpbConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSpbConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtSpbConta_LostFocus()
    TxtSpbConta.BackColor = &H80000005
End Sub
Private Sub TxtSpbCnpjCpf_GotFocus()
    TxtSpbCnpjCpf.SelStart = 0
    TxtSpbCnpjCpf.SelLength = Len(TxtSpbCnpjCpf)
    TxtSpbCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtSpbCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSpbCnpjCpf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtSpbCnpjCpf_LostFocus()
    If Len(TxtSpbCnpjCpf) > 0 Then
        If Len(RTrim(TxtSpbCnpjCpf)) < 11 Then
            MsgBox "Digite o CNPJ/CPF completo!", vbCritical + vbDefaultButton1 + vbOKOnly, "Atenção !!!"
            TxtSpbCnpjCpf.SetFocus
            Exit Sub
        End If
        CgcCpo = ""
        For A = 1 To Len(TxtSpbCnpjCpf)
            If Mid(TxtSpbCnpjCpf, A, 1) >= "0" And Mid(TxtSpbCnpjCpf, A, 1) <= "9" Then
                CgcCpo = CgcCpo + Mid(TxtSpbCnpjCpf, A, 1)
            End If
        Next A
        'If TxtFisJur = "F" Then
        CgcCpo = Right("000000000000" + CgcCpo, 11)
        TxtSpbCnpjCpf = Mid(CgcCpo, 1, 3) + "." + Mid(CgcCpo, 4, 3) + "." + Mid(CgcCpo, 7, 3) + "-" + Mid(CgcCpo, 10, 2)
        'Else
        'CgcCpo = RIGHT("0000000000000000" + CgcCpo, 14)
        'TxtSpbCnpjCpf = Mid(CgcCpo, 1, 2) + "." + Mid(CgcCpo, 3, 3) + "." + Mid(CgcCpo, 6, 3) + "/" + Mid(CgcCpo, 9, 4) + "-" + Mid(CgcCpo, 13, 2)
        'End If
        GetCgcCpf = TxtSpbCnpjCpf
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtSpbCnpjCpf.SetFocus
            Exit Sub
        End If
        If Opcao = "I" Then
            SQL = " SELECT * FROM CadFornecedor WHERE CNPJCPF = " + MSqlStr(TxtSpbCnpjCpf)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                MsgBox "CNPJ/CPF JÁ CADASTRADO PARA O FORNECEDOR" + Chr(13) + TblCons("Codigo") + "  " + TblCons("Nome"), vbExclamation, "Atenção !!!"
                Set TblCons = Nothing
            End If
        End If
    End If
    TxtSpbCnpjCpf.BackColor = &H80000005
End Sub
Private Sub TxtSPbNome_GotFocus()
    TxtSpbNome.SelStart = 0
    TxtSpbNome.SelLength = Len(TxtSpbNome)
    TxtSpbNome.BackColor = &H80000016
End Sub
Private Sub TxtSPbNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSPbNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtSPbNome_LostFocus()
    TxtSpbNome.BackColor = &H80000005
End Sub
Private Sub TxtSpbContaTipo_GotFocus()
    TxtSpbContaTipo.SelStart = 0
    TxtSpbContaTipo.SelLength = Len(TxtSpbContaTipo)
    TxtSpbContaTipo.BackColor = &H80000016
End Sub
Private Sub TxtSpbContaTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSpbContaTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtSpbContaTipo_LostFocus()
    TxtSpbContaTipo.BackColor = &H80000005
End Sub
Private Sub TxtSpbContaId_GotFocus()
    TxtSpbContaId.SelStart = 0
    TxtSpbContaId.SelLength = Len(TxtSpbContaId)
    TxtSpbContaId.BackColor = &H80000016
End Sub
Private Sub TxtSpbContaId_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSpbContaId_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtSpbContaId_LostFocus()
    TxtSpbContaId.BackColor = &H80000005
End Sub
Private Sub MCalcDac()
    If MVal(TxtCodigo) = 0 Then TxtCodigo = "": Exit Sub
    Calcular = 0: WZA = Left(TxtCodigo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DacR = Calcular - Int(Calcular / 11) * 11: DacV = 11 - DacR
    If DacV = 10 Or DacV = 11 Then Calcular = 0 Else Calcular = DacV
    TxtCodigo = Left(TxtCodigo, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub MCalcDacVinculo()
    If MVal(TxtVinculo) = 0 Then TxtVinculo = "": Exit Sub
    Calcular = 0: WZA = Left(TxtVinculo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DacR = Calcular - Int(Calcular / 11) * 11: DacV = 11 - DacR
    If DacV = 10 Or DacV = 11 Then Calcular = 0 Else Calcular = DacV
    TxtVinculo = Left(TxtVinculo, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub Exportar()
    SQL = " SELECT Count(CadFornecedor.Codigo) AS Linhas FROM CadFornecedor WHERE CadFornecedor.UltimaAlteracao IS NOT  NULL "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Regs = TblCons("Linhas")
    Set TblCons = Nothing
    If Regs <> 0 Then
        If Regs = 1 Then
            Ms$ = Ms$ + "EXISTE " + CStr(Regs) + " REGISTRO ALTERADO NESTE SISTEMA" + Chr(13)
        Else
            Ms$ = Ms$ + "EXISTEM " + CStr(Regs) + " REGISTROS ALTERADOS NESTE SISTEMA" + Chr(13)
        End If
        Ms$ = Ms$ + "DESEJA VALIDAR O SISTEMA INTEGRADO ???"
        Msg = MsgBox(Ms$, vbExclamation + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            SQL = " SELECT * FROM CadFornecedor WHERE CadFornecedor.UltimaAlteracao IS NOT  NULL "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Open "F:\Integrado\" + CaminhoOracle + "\Tmp\Forneced.Txt" For Append As #1
            TblCons.MoveFirst
100
            Print #1, "Codigo"; Tab(20); TblCons("Codigo")
            Print #1, "Tipo"; Tab(20); TblCons("Tipo")
            Print #1, "Nome"; Tab(20); TblCons("Nome")
            Print #1, "Razao"; Tab(20); TblCons("Razao")
            Print #1, "Cep"; Tab(20); TblCons("Cep")
            Print #1, "Endereco"; Tab(20); TblCons("Endereco")
            Print #1, "Numero"; Tab(20); TblCons("Numero")
            Print #1, "Bairro"; Tab(20); TblCons("Bairro")
            SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
            Set TblConsCep = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCep.EOF) Then
                Print #1, "Cidade"; Tab(20); TblConsCep("Nome")
                Print #1, "Uf"; Tab(20); TblConsCep("Uf")
            Else
                Print #1, "Cidade"; Tab(20); "Null"
                Print #1, "Uf"; Tab(20); "Null"
            End If
            Set TblConsCep = Nothing
            Print #1, "Cadastro"; Tab(20); TblCons("Cadastro")
            Print #1, "FisJur"; Tab(20); TblCons("FisJur")
            Print #1, "IERG"; Tab(20); TblCons("IERG")
            Print #1, "CNPJCPF"; Tab(20); TblCons("CNPJCPF")
            Print #1, "Fone1"; Tab(20); TblCons("Fone1")
            Print #1, "Fone2"; Tab(20); TblCons("Fone2")
            Print #1, "Celular"; Tab(20); TblCons("Celular")
            Print #1, "Fax"; Tab(20); TblCons("Fax")
            Print #1, "EMail"; Tab(20); TblCons("EMail")
            Print #1, "Representante"; Tab(20); TblCons("Representante")
            Print #1, "RepCep"; Tab(20); TblCons("RepCep")
            Print #1, "RepEndereco"; Tab(20); TblCons("RepEndereco")
            Print #1, "RepNumero"; Tab(20); TblCons("RepNumero")
            Print #1, "RepBairro"; Tab(20); TblCons("RepBairro")
            If Not IsNull(TblCons("RepCep")) Then
                SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("RepCep"))
                Set TblConsCep = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsCep.EOF) Then
                    Print #1, "Cidade"; Tab(20); TblConsCep("Nome")
                    Print #1, "Uf"; Tab(20); TblConsCep("Uf")
                Else
                    Print #1, "Cidade"; Tab(20); "Null"
                    Print #1, "Uf"; Tab(20); "Null"
                End If
                Set TblConsCep = Nothing
            Else
                Print #1, "Cidade"; Tab(20); "Null"
                Print #1, "Uf"; Tab(20); "Null"
            End If
            Print #1, "RepFone1"; Tab(20); TblCons("RepFone1")
            Print #1, "RepFone2"; Tab(20); TblCons("RepFone2")
            Print #1, "RepCelular"; Tab(20); TblCons("RepCelular")
            Print #1, "RepFax"; Tab(20); TblCons("RepFax")
            Print #1, "RepEMail"; Tab(20); TblCons("RepEMail")
            Print #1, "Observacao"; Tab(20); TblCons("Observacao")
            Print #1, "CatEntrPrazo"; Tab(20); TblCons("CatEntrPrazo")
            Print #1, "CatConformidade"; Tab(20); TblCons("CatConformidade")
            Print #1, "CatPreco"; Tab(20); TblCons("CatPreco")
            Print #1, "CatQualidade"; Tab(20); TblCons("CatQualidade")
            Print #1, "CatUnico"; Tab(20); TblCons("CatUnico")
            Print #1, "CatPosVenda"; Tab(20); TblCons("CatPosVenda")
            Print #1, "CatIso"; Tab(20); TblCons("CatIso")
            Print #1, "CatAtendimento"; Tab(20); TblCons("CatAtendimento")
            Print #1, "CatPagamento"; Tab(20); TblCons("CatPagamento")
            Print #1, "CatDisponibilidade"; Tab(20); TblCons("CatDisponibilidade")
            Print #1, "CatNecessario"; Tab(20); TblCons("CatNecessario")
            Print #1, "CatOutro"; Tab(20); TblCons("CatOutro")
            Print #1, "Categoria"; Tab(20); TblCons("Categoria")
            Print #1, "Ativo"; Tab(20); TblCons("Ativo")
            Print #1, "Senha"; Tab(20); TblCons("Senha")
            Print #1, String(80, "-")
            If TblCons.EOF Then GoTo 200
            TblCons.MoveNext
            If TblCons.EOF Then GoTo 200
            GoTo 100
200
            Set TblCons = Nothing
            Close 1
            SQL = "UPDATE CadFornecedor SET "
            SQL = SQL + " UltimaAlteracao = NULL"
            AbreTabela.SqlSELECT (SQL)
            Screen.MousePointer = 0
        End If
    End If
End Sub
Private Sub AJustaDac()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT * FROM CadFornecedor"
    Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
    TblFornecedor.MoveFirst
    While Not (TblFornecedor.EOF)
        CodVel = TblFornecedor("Codigo")
        Codigo = Left(TblFornecedor("Codigo"), 5)
        Calcular = 0: WZA = Codigo
        For AA = 1 To Len(WZA)
            Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
        Next AA
        DacR = Calcular - Int(Calcular / 11) * 11: DacV = 11 - DacR
        If DacV = 10 Or DacV = 11 Then Calcular = 0 Else Calcular = DacV
        SQL = "UPDATE CadFornecedor SET "
        SQL = SQL + " Codigo = " + MSqlStr(Codigo + "-" + Right(Str(Calcular), 1))
        'SQL = SQL + " , Tipo = " + MSqlStr("01")
        SQL = SQL + " WHERE Codigo = " + MSqlStr(CodVel)
        AbreTabela.SqlSELECT (SQL)
        Me.Caption = Codigo
        TblFornecedor.MoveNext
    Wend
    Set TblFornecedor = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ImportarCliente()
    MsgBox "Não funcionando - aguardar conversões", vbCritical, "Atenção!!!"
    Exit Sub
    Desativa_Botao
    Msg = MsgBox("Esta rotina inclui todos os Clientes como Fornecedores" + Chr(13) + Chr(13) + "Deseja confirmar esta operação ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        SQL = " SELECT * FROM CadFornecedorTipo"
        SQL = SQL + " WHERE "
        SQL = SQL + " Nome = " + MSqlStr("CLIENTE")
        Set TblTipo = AbreTabela.SqlSELECT(SQL)
        If TblTipo.EOF Then
            Set TblTipo = Nothing
            MsgBox "Não existe um tipo de Fornecedor Cadastrado como CLIENTE", vbCritical, "Atenção!!!"
            GoTo 1000
            Exit Sub
        Else
            Tipo = TblTipo("Codigo")
        End If
        Screen.MousePointer = vbHourglass
        SQL = " SELECT Max(CadFornecedor.Codigo) AS Codigo FROM CadFornecedor"
        Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        Codigo = Left(TblFornecedor("Codigo"), 5)
        '************************************************************************************************************************
        SQL = " SELECT * FROM CadCliente "
        SQL = SQL + " WHERE "
        SQL = SQL + " CnpjCpf IS NOT  NULL"
        SQL = SQL + " ORDER BY Codigo"
        Set TblCliente = AbreTabela.SqlSELECT(SQL)
        TblCliente.MoveFirst
        Titulo = Me.Caption
        While Not (TblCliente.EOF)
            CnpjCpf = TblCliente("CnpjCpf")
            SQL = " SELECT Codigo FROM CadFornecedor"
            SQL = SQL + " WHERE "
            SQL = SQL + " CnpjCpf = " + MSqlStr(CnpjCpf)
            Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
            If TblFornecedor.EOF Then
                Codigo = Left(Codigo, 5) + 1
                MascTip = "#####": MascCpo = Codigo: Mascara: TxtCodigo = MascRet
                MCalcDac
                Codigo = TxtCodigo
                TxtCodigo = ""
                SQL = " INSERT INTO CadFornecedor(" + Chr(13)
                SQL = SQL + " Codigo ," + Chr(13)
                SQL = SQL + " Tipo ," + Chr(13)
                SQL = SQL + " Nome ," + Chr(13)
                SQL = SQL + " Razao ," + Chr(13)
                SQL = SQL + " Cep ," + Chr(13)
                SQL = SQL + " Endereco ," + Chr(13)
                SQL = SQL + " Numero ," + Chr(13)
                SQL = SQL + " Bairro ," + Chr(13)
                SQL = SQL + " Cadastro ," + Chr(13)
                SQL = SQL + " FisJur ," + Chr(13)
                SQL = SQL + " IERG, " + Chr(13)
                SQL = SQL + " CNPJCPF, " + Chr(13)
                SQL = SQL + " Fone1, " + Chr(13)
                SQL = SQL + " Fone2, " + Chr(13)
                SQL = SQL + " Celular, " + Chr(13)
                SQL = SQL + " Fax, " + Chr(13)
                SQL = SQL + " EMail, " + Chr(13)
                SQL = SQL + " Representante, " + Chr(13)
                SQL = SQL + " RepCep, " + Chr(13)
                SQL = SQL + " RepEndereco, " + Chr(13)
                SQL = SQL + " RepNumero, " + Chr(13)
                SQL = SQL + " RepBairro, " + Chr(13)
                SQL = SQL + " RepFone1, " + Chr(13)
                SQL = SQL + " RepFone2, " + Chr(13)
                SQL = SQL + " RepCelular, " + Chr(13)
                SQL = SQL + " RepFax, " + Chr(13)
                SQL = SQL + " RepEMail, " + Chr(13)
                SQL = SQL + " Observacao, " + Chr(13)
                SQL = SQL + " CatEntrPrazo, " + Chr(13)
                SQL = SQL + " CatConformidade, " + Chr(13)
                SQL = SQL + " CatPreco, " + Chr(13)
                SQL = SQL + " CatQualidade, " + Chr(13)
                SQL = SQL + " CatUnico, " + Chr(13)
                SQL = SQL + " CatPosVenda, " + Chr(13)
                SQL = SQL + " CatIso, " + Chr(13)
                SQL = SQL + " CatAtendimento, " + Chr(13)
                SQL = SQL + " CatPagamento, " + Chr(13)
                SQL = SQL + " CatDisponibilidade, " + Chr(13)
                SQL = SQL + " CatNecessario, " + Chr(13)
                SQL = SQL + " CatOutro, " + Chr(13)
                SQL = SQL + " Ativo, " + Chr(13)
                SQL = SQL + " Categoria, " + Chr(13)
                SQL = SQL + " Senha, " + Chr(13)
                SQL = SQL + " UltimaAlteracao) " + Chr(13)
                SQL = SQL + " VALUES( " + Chr(13)
                On Error GoTo ErroNull
                SQL = SQL + MSqlStr(Codigo) + ", " + Chr(13) 'Codigo
                SQL = SQL + MSqlStr(Tipo) + ", " + Chr(13)   'Tipo
                SQL = SQL + MSqlStr(Replace(TblCliente("Nome"), "'", "´")) + " , " + Chr(13)   'Nome
                SQL = SQL + MSqlStr(Replace(TblCliente("NomeFat"), "'", "´")) + " , " + Chr(13)   'Razao
                SQL = SQL + MSqlStr(Replace(TblCliente("Cep"), "'", "´")) + " , " + Chr(13)   'Cep
                SQL = SQL + MSqlStr(Replace(TblCliente("Endereco"), "'", "´")) + " , " + Chr(13)   'Endereco
                SQL = SQL + MSqlStr(Replace(TblCliente("Numero"), "'", "´")) + " , " + Chr(13)   'Numero
                SQL = SQL + MSqlStr(Left(Replace(TblCliente("Bairro"), "'", "´"), 20)) + " , " + Chr(13)   'Bairro
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CDate(Date): Mascara
                SQL = SQL + MascRetSql + " , " + Chr(13)                        'Cadastro
                SQL = SQL + MSqlStr(Replace(TblCliente("FisJur"), "'", "´")) + " , " + Chr(13)   'FisJur
                SQL = SQL + MSqlStr(Replace(TblCliente("IeRg"), "'", "´")) + " , " + Chr(13)   'IERG
                SQL = SQL + MSqlStr(Replace(TblCliente("CnpjCpf"), "'", "´")) + " , " + Chr(13)   'CNPJCPF
                SQL = SQL + MSqlStr(Replace(TblCliente("Fone1"), "'", "´")) + " , " + Chr(13)   'Fone1
                SQL = SQL + MSqlStr(Replace(TblCliente("Fone2"), "'", "´")) + " , " + Chr(13)   'Fone2
                SQL = SQL + MSqlStr(Replace(TblCliente("Celular"), "'", "´")) + " , " + Chr(13)   'Celular
                SQL = SQL + MSqlStr(Replace(TblCliente("Fax"), "'", "´")) + " , " + Chr(13)   'Fax
                SQL = SQL + MSqlStr(Replace(TblCliente("Email"), "'", "´")) + " , " + Chr(13)   'EMail
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'Representante
                SQL = SQL + " Null" + " , " + Chr(13) 'RepCep
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'RepEndereco
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'RepNumero
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'RepBairro
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'RepFone1
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'RepFone2
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'RepCelular
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'RepFax
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'RepEMail
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'Observacao
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatEntrPrazo
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatConformidade
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatPreco
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatQualidade
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatUnico
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatPosVenda
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatIso
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatAtendimento
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatPagamento
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatDisponibilidade
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatNecessario
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'CatOutro
                SQL = SQL + MSqlStr("X") + " , " + Chr(13) 'Ativo
                SQL = SQL + MSqlStr("A") + " , " + Chr(13)   'Categoria
                SQL = SQL + MSqlStr(" ") + " , " + Chr(13)   'Senha
                MascMsg = "Nao": MascTip = "##/##/####": MascCpo = Format(Date, ddmmyy): Mascara
                SQL = SQL + MascRetSql
                SQL = SQL + " ) "
                On Error GoTo 0
                AbreTabela.SqlSELECT (SQL)
            End If
            Me.Caption = Titulo + "   Lendo Cliente : " + TblCliente("Codigo") + "     Incluindo Fornecedor " + Codigo
            TblCliente.MoveNext
        Wend
        Me.Caption = Titulo
        Screen.MousePointer = 0
    End If
1000
    Limpa_Campos
    Ativa_Botao
    Exit Sub
ErroNull:
    SQL = SQL + " Null , " + Chr(13)
    Resume Next
End Sub
'***********************************************************
'******************* Contato *******************************
'***********************************************************
Private Sub CmdContato_GotFocus(Index As Integer)
    ScrollContato.Value = 0
    FraContatoNavega.Left = 0
End Sub
Private Sub CmdContato_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdContato_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdContato(Index).SetFocus
End Sub
Private Sub CmdContato_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    If ColunaContatoSel = "" Then ColunaContatoSel = "Sequencia"
    If Index = 2 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " CadFornecedorContatoTmp.Sequencia AS " + DBGridContato.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadFornecedorContatoTmp.Nome AS " + DBGridContato.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CadFornecedorContatoTmp.Funcao AS " + DBGridContato.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadFornecedorContatoTmp.Fone AS " + DBGridContato.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " CadFornecedorContatoTmp.Celular AS " + DBGridContato.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " CadFornecedorContatoTmp.Email AS " + DBGridContato.Columns(5).DataField + "   " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " CadFornecedorContatoTmp"
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaContatoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaContatoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",CadFornecedorContatoTmp.Sequencia"
        Else
            SQL = SQL + " ORDER BY CadFornecedorContatoTmp.Sequencia"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridCadFornecedorContato.Close
        On Error GoTo 0
        TblGridCadFornecedorContato.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridContato.DataSource = TblGridCadFornecedorContato
        If Not (TblGridCadFornecedorContato.EOF) Then TblGridCadFornecedorContato.MoveFirst
        '---------------------------------------------------------
        CmdContatoDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridContato(0) = "" Then
        TxtGridContato(0).SetFocus
        Exit Sub
    End If
     '-----------------------------------------
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção!!!"
        Exit Sub
    End If
    If TxtGridContato(0) = "" Then TxtGridContato(0).SetFocus: Exit Sub
    If TxtGridContato(1) = "" Then TxtGridContato(1).SetFocus: Exit Sub
    If TxtGridContato(2) = "" Then TxtGridContato(2).SetFocus: Exit Sub
    If TxtGridContato(3) = "" Then TxtGridContato(3).SetFocus: Exit Sub
    'If TxtGridContato(4) = "" Then TxtGridContato(4).SetFocus: Exit Sub
    'If TxtGridContato(5) = "" Then TxtGridContato(5).SetFocus: Exit Sub
    '---------------- GRAVAR -----------------
    SQL = " DELETE CadFornecedorContatoTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Sequencia = " + MSqlStr(TxtGridContato(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = " INSERT INTO CadFornecedorContatoTmp (" + Chr(13)
        SQL = SQL + " Codigo" + ", " + Chr(13)
        SQL = SQL + " Sequencia" + ", " + Chr(13)
        SQL = SQL + " Nome" + ", " + Chr(13)
        SQL = SQL + " Funcao" + ", " + Chr(13)
        SQL = SQL + " Fone" + ", " + Chr(13)
        SQL = SQL + " Celular" + ", " + Chr(13)
        SQL = SQL + " Email" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridContato(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridContato(1)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridContato(2)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridContato(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridContato(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridContato(5)) + ") " + Chr(13)
         AbreTabela.SqlSELECT (SQL)
    End If
    '---------------------------------------------------------
    DisplayContato
    '---------------------------------------------------------
    For A = 0 To 5
        TxtGridContato(A) = ""
    Next A
    TxtGridContato(0).SetFocus
End Sub
Private Sub DisplayContato()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadFornecedorContatoTmp.Sequencia AS " + DBGridContato.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadFornecedorContatoTmp.Nome AS " + DBGridContato.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadFornecedorContatoTmp.Funcao AS " + DBGridContato.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadFornecedorContatoTmp.Fone AS " + DBGridContato.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadFornecedorContatoTmp.Celular AS " + DBGridContato.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " CadFornecedorContatoTmp.Email AS " + DBGridContato.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadFornecedorContatoTmp"
    SQL = SQL + " ORDER BY CadFornecedorContatoTmp.Sequencia"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridCadFornecedorContato.Close
    On Error GoTo 0
    TblGridCadFornecedorContato.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridContato.DataSource = TblGridCadFornecedorContato
    If Not (TblGridCadFornecedorContato.EOF) Then TblGridCadFornecedorContato.MoveLast
'***********************************************************
    CmdContatoScroll.Min = 1
    If TblGridCadFornecedorContato.RecordCount > 2 Then
       CmdContatoScroll.Max = TblGridCadFornecedorContato.RecordCount
    Else
       CmdContatoScroll.Max = 2
    End If
    CmdContatoScroll.Value = CmdContatoScroll.Max
'***********************************************************
End Sub
Private Sub CmdContatoFirst_Click()
    On Error Resume Next
    If Not (TblGridCadFornecedorContato.EOF) Then TblGridCadFornecedorContato.MoveFirst
    CmdContatoFirst.SetFocus
'***********************************************************
    CmdContatoScroll.Min = 1
    CmdContatoScroll.Value = 1
    CmdContatoDisp
'***********************************************************
End Sub
Private Sub CmdContatoPrevious_Click()
    On Error Resume Next
    If Not TblGridCadFornecedorContato.BOF Then TblGridCadFornecedorContato.MovePrevious
    If DBGridContato.Row < 0 Then TblGridCadFornecedorContato.MoveFirst
    CmdContatoPrevious.SetFocus
'***********************************************************
    If CmdContatoScroll.Value > CmdContatoScroll.Min Then CmdContatoScroll.Value = CmdContatoScroll.Value - 1
    CmdContatoDisp
'***********************************************************
End Sub
Private Sub CmdContatoNext_Click()
    On Error Resume Next
    If Not TblGridCadFornecedorContato.EOF Then TblGridCadFornecedorContato.MoveNext
    If DBGridContato.Row < 0 Then TblGridCadFornecedorContato.MoveLast
    CmdContatoNext.SetFocus
'***********************************************************
    If CmdContatoScroll.Value > CmdContatoScroll.Min Then CmdContatoScroll.Value = CmdContatoScroll.Value + 1
    CmdContatoDisp
'***********************************************************
End Sub
Private Sub CmdContatoLast_Click()
    On Error Resume Next
    If Not (TblGridCadFornecedorContato.EOF) Then TblGridCadFornecedorContato.MoveLast
    CmdContatoLast.SetFocus
'***********************************************************
    CmdContatoScroll.Min = 1
    CmdContatoScroll.Value = CmdContatoScroll.Max
'***********************************************************
End Sub
Private Sub CmdContatoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCadFornecedorContato.EOF) Then TblGridCadFornecedorContato.MoveFirst
    For A = 1 To CmdContatoScroll.Value - 1
        If Not TblGridCadFornecedorContato.EOF Then TblGridCadFornecedorContato.MoveNext
    Next A
    If DBGridContato.Row < 0 Then TblGridCadFornecedorContato.MoveLast
    CmdContatoDisp
End Sub
Private Sub CmdContatoDisp()
   On Error Resume Next
    ColunaContatoSel = DBGridContato.Columns(DBGridContato.SelStartCol).DataField
    CmdContato(2).ToolTipText = "Classificar por " + ColunaContatoSel
    On Error Resume Next
    For A = 0 To 5
        TxtGridContato(A) = DBGridContato.Columns(A)
    Next A
 End Sub
Private Sub DBGridContato_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaContatoSel = DBGridContato.Columns(DBGridContato.SelStartCol).DataField
    CmdContato(2).ToolTipText = "Classificar por " + ColunaContatoSel
    On Error Resume Next
    For A = 0 To 5
        TxtGridContato(A) = DBGridContato.Columns(A)
    Next A
    TxtGridContato(0).SetFocus
End Sub
Private Sub TxtGridContato_GotFocus(Index As Integer)
     If Index = 0 Then
         TxtGridContato(0).ToolTipText = "Sequencial automático - Branquear para sair"
         If (TxtGridContato(Index) = "" Or MVal(TxtGridContato(Index)) = 0) Then
             SQL = " SELECT Max(Sequencia) FROM CadFornecedorContatoTmp"
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             If IsNull(TblCons(0)) Then
                 Sequencial = 1
             Else
                 Sequencial = TblCons(0) + 1
             End If
             Set TblCons = Nothing
             TxtGridContato(0) = MFormat(Sequencial, "###")
             '----------------------------------------------------------------------------------
             SQL = " SELECT Max(Sequencia) FROM CadFornecedorContatoTmp"
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             If Not (IsNull(TblCons(0))) Then
                 If Sequencia < TblCons(0) + 1 Then
                     Sequencia = TblCons(0) + 1
                     TxtGridContato(0) = MFormat(Sequencial, "###")
                 End If
             End If
             Set TblCons = Nothing
         End If
     End If
    '----------------------------------------------------------------------------------
    '---------------------------------------------------------
    TxtGridContato(Index).SelStart = 0
    TxtGridContato(Index).SelLength = Len(TxtGridContato(Index))
    TxtGridContato(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridContato(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollContato.Value = ScrollPosicao
    FraContatoNavega.Left = -ScrollContato.Value
End Sub
Private Sub TxtGridContato_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    'FAÇATRATAMENTOPARA BUSCARGRID
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridContato(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridContato(Index)
            FrmGridCadSequencia.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridContato_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridContato(0) = "" Then CmdOkEfetivar(7).SetFocus: Exit Sub
        If Index = 5 Then
            CmdContato(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
   If Index = 5 Then
          KeyAscii = Asc(LCase(Chr(KeyAscii)))
   End If
End Sub
Private Sub TxtGridContato_LostFocus(Index As Integer)
    Dim Masc(5) As String
    Masc(0) = "###"                     'Sequencia
    Masc(1) = ""                        'Nome
    Masc(2) = ""                        'Funcao
    Masc(3) = ""                        'Fone
    Masc(4) = ""                        'Celular
    Masc(5) = ""                        'Email
    TxtGridContato(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridContato(0) = "" And FocoPoint = False Then
        For A = 0 To 5
            TxtGridContato(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridContato(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridContato(Index): Mascara: TxtGridContato(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadFornecedorContatoTmp.Sequencia AS " + DBGridContato.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadFornecedorContatoTmp.Nome AS " + DBGridContato.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadFornecedorContatoTmp.Funcao AS " + DBGridContato.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadFornecedorContatoTmp.Fone AS " + DBGridContato.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CadFornecedorContatoTmp.Celular AS " + DBGridContato.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " CadFornecedorContatoTmp.Email AS " + DBGridContato.Columns(5).DataField + "   " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " CadFornecedorContatoTmp"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadFornecedorContatoTmp.Sequencia = " + MSqlStr(TxtGridContato(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 5
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridContato(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridContato(A): Mascara: TxtGridContato(A) = MascRet
                        End If
                    Else
                        TxtGridContato(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
     End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    Set TblFornecedor = Nothing
    Set TblFornecedorAux = Nothing
End Sub

